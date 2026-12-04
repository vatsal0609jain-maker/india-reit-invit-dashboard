"""Auditable quantitative metrics engine for Listed Indian REITs & InvITs.

Reads exclusively from `data/reit_invit.db` and computes:
1. Latest price, TTM DPU, realized TTM Yield, partial-year Annualized Yield
   (`is_partial_ttm`, `annualized_yield_pct`), and Section 10(23FC)/115UA
   tax-head mix (% Interest, % Dividend, % Capital Repayment, % Other).
2. Explicit Total Return Attribution (1Y and 3Y):
   - 1Y: `price_return_1y_pct`, `cash_dist_return_1y_pct`, `tr_1y_cagr_pct`,
     plus `start_price_1y`, `cum_dpu_1y_inr`, `days_1y`.
   - 3Y: `price_cagr_3y_pct`, `tr_3y_cagr_pct`, plus `start_price_3y`,
     `cum_dpu_3y_inr`, `days_3y`.
3. Valuation (NAV Premium/Discount %), Balance Sheet Leverage (Net Debt/GAV %),
   and Operational Visibility KPIs.
4. Trailing 1Y Risk & Risk-Adjusted Metrics (Annualized Volatility, Sharpe
   Ratio vs. configurable India 10Y G-Sec / T-Bill proxy, Max Drawdown).
5. Institutional Composite Score (0-100) using `annualized_yield_pct` with
   dynamic NaN weight re-normalization and strictly numeric integer Rank.

Run via:
    python -m src.compute_metrics
"""

from __future__ import annotations

import sqlite3
from datetime import date
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import numpy as np
import pandas as pd
from dateutil.relativedelta import relativedelta

# ---------------------------------------------------------------------------
# Configuration & Constants
# ---------------------------------------------------------------------------
PROJECT_ROOT = Path(__file__).resolve().parent.parent
DB_PATH = PROJECT_ROOT / "data" / "reit_invit.db"

RISK_FREE_RATE: float = 0.065  # 6.50% India 10Y G-Sec / T-Bill proxy
TRADING_DAYS_PER_YEAR: int = 252
MIN_CALENDAR_SPAN_1Y_DAYS: int = 330
MIN_TRADING_OBS_1Y_RISK: int = 60
PARTIAL_TTM_THRESHOLD_DAYS: int = 350
MAX_ANNUALIZED_YIELD_CAP_PCT: float = 25.0
MAX_LOOKBACK_STALE_DAYS: int = 30
EX_DATE_ALIGN_TOLERANCE_DAYS: int = 10

COMPOSITE_WEIGHTS: Dict[str, float] = {
    "annualized_yield_pct": 0.30,
    "nav_premium_discount_pct": 0.25,
    "net_debt_to_gav_pct": 0.20,
    "sharpe_ratio": 0.15,
    "operational_metric_value": 0.10,
}


# ---------------------------------------------------------------------------
# Database Reader
# ---------------------------------------------------------------------------
def load_database_tables(
    db_path: Path = DB_PATH,
) -> Tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """Read `trusts`, `daily_prices`, and `distributions` exclusively from SQLite."""
    if not db_path.exists():
        raise FileNotFoundError(
            f"SQLite database not found at {db_path}. Run `python -m src.fetch_data` first."
        )

    with sqlite3.connect(db_path) as conn:
        trusts_df = pd.read_sql_query("SELECT * FROM trusts ORDER BY trust_id", conn)
        prices_df = pd.read_sql_query(
            "SELECT trust_id, date, open, high, low, close, adj_close, volume "
            "FROM daily_prices ORDER BY trust_id, date",
            conn,
        )
        dists_df = pd.read_sql_query(
            "SELECT trust_id, ex_date, amount_inr, interest_inr, dividend_inr, "
            "capital_repayment_inr, other_inr, quarter, record_date, "
            "raw_disclosure_text, source "
            "FROM distributions ORDER BY trust_id, ex_date",
            conn,
        )

    return trusts_df, prices_df, dists_df


# ---------------------------------------------------------------------------
# Distribution-Adjusted Total Return Index (TRI)
# ---------------------------------------------------------------------------
def build_trust_tri(
    trust_prices: pd.DataFrame,
    trust_dists: pd.DataFrame,
) -> pd.DataFrame:
    """Construct daily Distribution-Adjusted TRI starting at 100.0 on day 1.

    Every reconciled distribution is reinvested on its ex-date (or first
    subsequent trading day within 10 calendar days for holidays / thinly
    traded InvITs) at that day's raw closing price:
        TRI_t = TRI_{t-1} * (Close_t + DPU_t) / Close_{t-1}
    """
    if trust_prices.empty:
        return pd.DataFrame(columns=["date", "dt", "close", "dpu_ex_date", "tri"])

    df = trust_prices[["date", "close"]].copy()
    df["dt"] = pd.to_datetime(df["date"])
    df = df.sort_values("dt").reset_index(drop=True)
    df["dpu_ex_date"] = 0.0

    if not trust_dists.empty and len(df) > 1:
        trading_dates = df["dt"].to_numpy()
        first_dt = trading_dates[0]
        last_dt = trading_dates[-1]

        for _, drow in trust_dists.iterrows():
            ex_dt = pd.Timestamp(drow["ex_date"])
            amt = float(drow["amount_inr"])
            if amt <= 0.0 or ex_dt <= first_dt or ex_dt > last_dt:
                continue
            pos = int(np.searchsorted(trading_dates, ex_dt.to_datetime64(), side="left"))
            if pos < len(df):
                aligned_dt = pd.Timestamp(trading_dates[pos])
                if (aligned_dt - ex_dt).days <= EX_DATE_ALIGN_TOLERANCE_DAYS:
                    df.loc[pos, "dpu_ex_date"] += amt

    closes = df["close"].to_numpy(dtype=float)
    dpus = df["dpu_ex_date"].to_numpy(dtype=float)

    if len(closes) == 1:
        df["tri"] = np.array([100.0], dtype=float)
    else:
        factors = np.ones(len(closes), dtype=float)
        factors[1:] = (closes[1:] + dpus[1:]) / closes[:-1]
        df["tri"] = 100.0 * np.cumprod(factors)

    return df


# ---------------------------------------------------------------------------
# Lookback & Return Attribution Helpers
# ---------------------------------------------------------------------------
def _find_prior_row(
    tri_df: pd.DataFrame,
    target_date: date,
    max_stale_days: int = MAX_LOOKBACK_STALE_DAYS,
) -> Optional[pd.Series]:
    """Return the nearest trading-day row on or before `target_date`.

    Returns `None` if no trading data exists on or before `target_date` (e.g.,
    listing occurred after the lookback horizon) or if the nearest prior row
    is more than `max_stale_days` calendar days older than `target_date`.
    """
    if tri_df.empty:
        return None
    target_ts = pd.Timestamp(target_date)
    prior = tri_df[tri_df["dt"] <= target_ts]
    if prior.empty:
        return None
    row = prior.iloc[-1]
    if (target_ts - row["dt"]).days > max_stale_days:
        return None
    return row


def _point_to_point_price_return(
    tri_df: pd.DataFrame,
    latest_dt: date,
    latest_price: float,
    offset: relativedelta,
) -> float:
    """Compute point-to-point raw price return (%) over `offset`."""
    target = latest_dt - offset
    start_row = _find_prior_row(tri_df, target)
    if start_row is None or float(start_row["close"]) <= 0.0:
        return float("nan")
    return ((latest_price / float(start_row["close"])) - 1.0) * 100.0


def _horizon_return_attribution(
    tri_df: pd.DataFrame,
    trust_dists: pd.DataFrame,
    latest_dt: date,
    latest_price: float,
    latest_tri: float,
    years: int,
) -> Tuple[float, float, float, Optional[str], float, float, float, float]:
    """Compute horizon Price Return/CAGR, Cash Distribution Return, and TRI CAGR.

    Returns:
        (
            price_ret_or_cagr_pct,  # point-to-point for 1Y; annualized CAGR for 3Y
            cash_dist_ret_pct,      # cum_dpu / start_price * 100
            tr_cagr_pct,            # exact day-count reinvested TRI CAGR
            start_date_str,
            start_price_inr,
            start_tri,
            cum_dpu_inr,
            days,
        )
    """
    target = latest_dt - relativedelta(years=years)
    start_row = _find_prior_row(tri_df, target)
    if start_row is None or float(start_row["tri"]) <= 0.0 or float(start_row["close"]) <= 0.0:
        return (
            float("nan"),
            float("nan"),
            float("nan"),
            None,
            float("nan"),
            float("nan"),
            float("nan"),
            float("nan"),
        )

    start_dt = start_row["dt"].date()
    days = float((latest_dt - start_dt).days)
    if days <= 0.0:
        return (
            float("nan"),
            float("nan"),
            float("nan"),
            None,
            float("nan"),
            float("nan"),
            float("nan"),
            float("nan"),
        )

    start_price = float(start_row["close"])
    start_tri = float(start_row["tri"])

    if years == 1:
        price_metric_pct = ((latest_price / start_price) - 1.0) * 100.0
    else:
        price_metric_pct = ((latest_price / start_price) ** (365.25 / days) - 1.0) * 100.0

    tr_cagr_pct = ((latest_tri / start_tri) ** (365.25 / days) - 1.0) * 100.0

    cum_dpu = 0.0
    if not trust_dists.empty:
        ex_dates = pd.to_datetime(trust_dists["ex_date"]).dt.date
        mask = (ex_dates > start_dt) & (ex_dates <= latest_dt)
        cum_dpu = float(trust_dists.loc[mask, "amount_inr"].sum())

    cash_dist_ret_pct = (cum_dpu / start_price) * 100.0

    return (
        price_metric_pct,
        cash_dist_ret_pct,
        tr_cagr_pct,
        str(start_row["date"]),
        start_price,
        start_tri,
        round(cum_dpu, 4),
        days,
    )


def _trailing_1y_risk_metrics(
    tri_df: pd.DataFrame,
    latest_dt: date,
    risk_free_rate: float,
) -> Tuple[float, float, float]:
    """Compute trailing 1Y annualized volatility (%), Sharpe ratio, and max drawdown (%).

    Requires a full ~1Y calendar span (>= 330 days) and at least 60 trading
    observations so newly listed trusts (e.g. Bagmane REIT) cleanly return NaN
    rather than distorted extrapolated Sharpe ratios.
    """
    target_1y = latest_dt - relativedelta(years=1)
    start_row = _find_prior_row(tri_df, target_1y)
    if start_row is None:
        return float("nan"), float("nan"), float("nan")

    span_days = (latest_dt - start_row["dt"].date()).days
    if span_days < MIN_CALENDAR_SPAN_1Y_DAYS:
        return float("nan"), float("nan"), float("nan")

    window = tri_df[tri_df["dt"] >= start_row["dt"]].copy()
    if len(window) < MIN_TRADING_OBS_1Y_RISK:
        return float("nan"), float("nan"), float("nan")

    daily_ret = window["tri"].pct_change().dropna()
    if len(daily_ret) < MIN_TRADING_OBS_1Y_RISK - 1:
        return float("nan"), float("nan"), float("nan")

    daily_std = float(daily_ret.std(ddof=1))
    ann_vol = daily_std * np.sqrt(TRADING_DAYS_PER_YEAR)
    ann_vol_pct = ann_vol * 100.0

    ann_return = float(daily_ret.mean()) * TRADING_DAYS_PER_YEAR
    sharpe = (ann_return - risk_free_rate) / ann_vol if ann_vol > 0.0 else float("nan")

    running_peak = window["tri"].cummax()
    drawdowns = (window["tri"] / running_peak - 1.0) * 100.0
    max_dd_pct = float(drawdowns.min())

    return ann_vol_pct, sharpe, max_dd_pct


# ---------------------------------------------------------------------------
# Institutional Composite Scoring & Numeric Ranking
# ---------------------------------------------------------------------------
def _apply_composite_scoring(df: pd.DataFrame) -> pd.DataFrame:
    """Compute percentile-based Composite Score (0-100) with dynamic NaN re-normalization.

    Uses `annualized_yield_pct` in the 30% yield bucket so newly listed trusts
    with partial-year payouts (e.g. 2 quarters post-IPO) are evaluated fairly
    against mature 4-quarter peers.
    """
    scored = df.copy()
    active_mask = scored["latest_price_inr"].notna() & (scored["latest_price_inr"] > 0)

    scored["pct_yield"] = np.nan
    scored["pct_valuation"] = np.nan
    scored["pct_leverage"] = np.nan
    scored["pct_sharpe"] = np.nan
    scored["pct_operational"] = np.nan

    if active_mask.any():
        act = scored.loc[active_mask]
        scored.loc[active_mask, "pct_yield"] = (
            act["annualized_yield_pct"].rank(
                pct=True, ascending=True, method="average"
            )
            * 100.0
        )
        scored.loc[active_mask, "pct_valuation"] = (
            act["nav_premium_discount_pct"].rank(
                pct=True, ascending=False, method="average"
            )
            * 100.0
        )
        scored.loc[active_mask, "pct_leverage"] = (
            act["net_debt_to_gav_pct"].rank(pct=True, ascending=False, method="average")
            * 100.0
        )
        scored.loc[active_mask, "pct_sharpe"] = (
            act["sharpe_ratio"].rank(pct=True, ascending=True, method="average") * 100.0
        )
        for cat in ("REIT", "InvIT"):
            cat_mask = active_mask & (scored["category"] == cat)
            if cat_mask.any():
                scored.loc[cat_mask, "pct_operational"] = (
                    scored.loc[cat_mask, "operational_metric_value"].rank(
                        pct=True, ascending=True, method="average"
                    )
                    * 100.0
                )

    pct_col_map: List[Tuple[str, float]] = [
        ("pct_yield", COMPOSITE_WEIGHTS["annualized_yield_pct"]),
        ("pct_valuation", COMPOSITE_WEIGHTS["nav_premium_discount_pct"]),
        ("pct_leverage", COMPOSITE_WEIGHTS["net_debt_to_gav_pct"]),
        ("pct_sharpe", COMPOSITE_WEIGHTS["sharpe_ratio"]),
        ("pct_operational", COMPOSITE_WEIGHTS["operational_metric_value"]),
    ]

    weighted_sum = np.zeros(len(scored), dtype=float)
    active_weight = np.zeros(len(scored), dtype=float)
    for col, weight in pct_col_map:
        vals = scored[col].to_numpy(dtype=float)
        valid = ~np.isnan(vals)
        weighted_sum = np.where(valid, weighted_sum + vals * weight, weighted_sum)
        active_weight = np.where(valid, active_weight + weight, active_weight)

    scored["composite_score"] = np.where(
        active_weight > 0.0, weighted_sum / active_weight, np.nan
    )
    scored["score_weight_coverage_pct"] = active_weight * 100.0

    scored = scored.sort_values(
        by=["composite_score", "annualized_yield_pct", "trust_id"],
        ascending=[False, False, True],
        na_position="last",
    ).reset_index(drop=True)

    scored.insert(0, "rank", np.arange(1, len(scored) + 1, dtype=int))
    return scored


# ---------------------------------------------------------------------------
# Main Metrics Engine Entrypoint
# ---------------------------------------------------------------------------
def compute_all_metrics(
    db_path: Path = DB_PATH,
    risk_free_rate: float = RISK_FREE_RATE,
) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """Compute the full institutional metrics table and daily TRI panel.

    Guarantees all 13 trusts from SQLite appear in the returned `metrics_df`.
    """
    trusts_df, prices_df, dists_df = load_database_tables(db_path)

    records: List[Dict[str, object]] = []
    tri_frames: List[pd.DataFrame] = []

    for _, trow in trusts_df.iterrows():
        tid = str(trow["trust_id"])
        t_prices = prices_df[prices_df["trust_id"] == tid]
        t_dists = dists_df[dists_df["trust_id"] == tid]

        tri_df = build_trust_tri(t_prices, t_dists)
        if not tri_df.empty:
            tri_copy = tri_df[["date", "close", "dpu_ex_date", "tri"]].copy()
            tri_copy.insert(0, "trust_id", tid)
            tri_frames.append(tri_copy)

        if tri_df.empty:
            latest_price = float("nan")
            price_date_str: Optional[str] = None
            earliest_price_dt: Optional[date] = None
            latest_dt: Optional[date] = None
            latest_tri = float("nan")
            listing_days: Optional[int] = None
        else:
            earliest_row = tri_df.iloc[0]
            latest_row = tri_df.iloc[-1]
            latest_price = float(latest_row["close"])
            price_date_str = str(latest_row["date"])
            earliest_price_dt = earliest_row["dt"].date()
            latest_dt = latest_row["dt"].date()
            latest_tri = float(latest_row["tri"])
            listing_days = int((latest_dt - earliest_price_dt).days)

        # TTM Distribution, Partial-Year Annualization & Tax-Split Mix
        ttm_dpu = float("nan")
        ttm_yield_pct = float("nan")
        annualized_yield_pct = float("nan")
        is_partial_ttm = False
        ttm_dist_count = 0
        ttm_interest_pct = float("nan")
        ttm_dividend_pct = float("nan")
        ttm_capital_repayment_pct = float("nan")
        ttm_other_pct = float("nan")

        if latest_dt is not None:
            ttm_cutoff = pd.Timestamp(latest_dt) - pd.Timedelta(days=365)
            latest_ts = pd.Timestamp(latest_dt)
            if not t_dists.empty:
                ex_ts = pd.to_datetime(t_dists["ex_date"])
                ttm_mask = (ex_ts > ttm_cutoff) & (ex_ts <= latest_ts)
                ttm_df = t_dists.loc[ttm_mask]
            else:
                ttm_df = pd.DataFrame()

            ttm_dist_count = int(len(ttm_df))
            ttm_dpu = float(ttm_df["amount_inr"].sum()) if ttm_dist_count > 0 else 0.0

            is_partial_ttm = bool(
                listing_days is not None and listing_days < PARTIAL_TTM_THRESHOLD_DAYS
            )

            if latest_price > 0.0:
                ttm_yield_pct = (ttm_dpu / latest_price) * 100.0
                if is_partial_ttm and 0 < ttm_dist_count < 4:
                    ann_dpu = ttm_dpu * (4.0 / float(ttm_dist_count))
                    annualized_yield_pct = min(
                        (ann_dpu / latest_price) * 100.0,
                        MAX_ANNUALIZED_YIELD_CAP_PCT,
                    )
                else:
                    annualized_yield_pct = ttm_yield_pct

            if ttm_dpu > 0.0 and not ttm_df.empty:
                split_rows = ttm_df.dropna(
                    subset=["interest_inr", "dividend_inr", "capital_repayment_inr"]
                )
                split_denom = float(split_rows["amount_inr"].sum())
                if split_denom > 0.0:
                    ttm_interest_pct = (
                        float(split_rows["interest_inr"].sum()) / split_denom * 100.0
                    )
                    ttm_dividend_pct = (
                        float(split_rows["dividend_inr"].sum()) / split_denom * 100.0
                    )
                    ttm_capital_repayment_pct = (
                        float(split_rows["capital_repayment_inr"].sum())
                        / split_denom
                        * 100.0
                    )
                    ttm_other_pct = (
                        float(split_rows["other_inr"].fillna(0.0).sum())
                        / split_denom
                        * 100.0
                    )

        # Price Returns, Return Attribution (1Y & 3Y), and Risk Metrics
        if latest_dt is not None and not np.isnan(latest_price):
            ret_1m = _point_to_point_price_return(
                tri_df, latest_dt, latest_price, relativedelta(months=1)
            )
            ret_3m = _point_to_point_price_return(
                tri_df, latest_dt, latest_price, relativedelta(months=3)
            )
            ret_6m = _point_to_point_price_return(
                tri_df, latest_dt, latest_price, relativedelta(months=6)
            )
            (
                price_return_1y_pct,
                cash_dist_return_1y_pct,
                tr_1y_cagr_pct,
                start_date_1y,
                start_price_1y,
                tri_start_1y,
                cum_dpu_1y_inr,
                days_1y,
            ) = _horizon_return_attribution(
                tri_df, t_dists, latest_dt, latest_price, latest_tri, years=1
            )
            (
                price_cagr_3y_pct,
                _cash_dist_3y_pct,
                tr_3y_cagr_pct,
                start_date_3y,
                start_price_3y,
                tri_start_3y,
                cum_dpu_3y_inr,
                days_3y,
            ) = _horizon_return_attribution(
                tri_df, t_dists, latest_dt, latest_price, latest_tri, years=3
            )
            ann_vol_pct, sharpe_ratio, max_dd_1y_pct = _trailing_1y_risk_metrics(
                tri_df, latest_dt, risk_free_rate
            )
        else:
            ret_1m = ret_3m = ret_6m = float("nan")
            price_return_1y_pct = cash_dist_return_1y_pct = tr_1y_cagr_pct = float("nan")
            price_cagr_3y_pct = tr_3y_cagr_pct = float("nan")
            start_date_1y = start_date_3y = None
            start_price_1y = tri_start_1y = cum_dpu_1y_inr = days_1y = float("nan")
            start_price_3y = tri_start_3y = cum_dpu_3y_inr = days_3y = float("nan")
            ann_vol_pct = sharpe_ratio = max_dd_1y_pct = float("nan")

        # Valuation vs. Published NAV
        published_nav = (
            float(trow["published_nav_inr"])
            if pd.notna(trow["published_nav_inr"])
            else float("nan")
        )
        nav_prem_disc = (
            ((latest_price - published_nav) / published_nav) * 100.0
            if (
                not np.isnan(latest_price)
                and not np.isnan(published_nav)
                and published_nav > 0.0
            )
            else float("nan")
        )

        records.append(
            {
                "trust_id": tid,
                "name": str(trow["name"]),
                "short_name": str(trow["short_name"]),
                "category": str(trow["category"]),
                "sub_sector": str(trow["sub_sector"]),
                "nse_symbol": str(trow["nse_symbol"]),
                "bse_code": str(trow["bse_code"]),
                "active_ticker": trow["active_ticker"],
                "ticker_status": str(trow["ticker_status"]),
                "price_row_count": int(trow["price_row_count"]),
                "listing_date": trow["listing_date"],
                "listing_days": listing_days,
                "sponsor": trow["sponsor"],
                "latest_price_inr": latest_price,
                "price_date": price_date_str,
                "tri_end": latest_tri,
                "ttm_dpu_inr": ttm_dpu,
                "ttm_dist_count": ttm_dist_count,
                "is_partial_ttm": is_partial_ttm,
                "ttm_yield_pct": ttm_yield_pct,
                "annualized_yield_pct": annualized_yield_pct,
                "ttm_interest_pct": ttm_interest_pct,
                "ttm_dividend_pct": ttm_dividend_pct,
                "ttm_capital_repayment_pct": ttm_capital_repayment_pct,
                "ttm_other_pct": ttm_other_pct,
                "price_ret_1m_pct": ret_1m,
                "price_ret_3m_pct": ret_3m,
                "price_ret_6m_pct": ret_6m,
                "price_return_1y_pct": price_return_1y_pct,
                "cash_dist_return_1y_pct": cash_dist_return_1y_pct,
                "tr_1y_cagr_pct": tr_1y_cagr_pct,
                "price_cagr_3y_pct": price_cagr_3y_pct,
                "tr_3y_cagr_pct": tr_3y_cagr_pct,
                "start_date_1y": start_date_1y,
                "start_price_1y": start_price_1y,
                "tri_start_1y": tri_start_1y,
                "cum_dpu_1y_inr": cum_dpu_1y_inr,
                "days_1y": days_1y,
                "start_date_3y": start_date_3y,
                "start_price_3y": start_price_3y,
                "tri_start_3y": tri_start_3y,
                "cum_dpu_3y_inr": cum_dpu_3y_inr,
                "days_3y": days_3y,
                "published_nav_inr": published_nav,
                "nav_as_of_date": trow["nav_as_of_date"],
                "nav_premium_discount_pct": nav_prem_disc,
                "net_debt_to_gav_pct": (
                    float(trow["net_debt_to_gav_pct"])
                    if pd.notna(trow["net_debt_to_gav_pct"])
                    else float("nan")
                ),
                "operational_metric_label": trow["operational_metric_label"],
                "operational_metric_value": (
                    float(trow["operational_metric_value"])
                    if pd.notna(trow["operational_metric_value"])
                    else float("nan")
                ),
                "wale_years": (
                    float(trow["wale_years"])
                    if pd.notna(trow["wale_years"])
                    else float("nan")
                ),
                "credit_rating": trow["credit_rating"],
                "annualized_volatility_pct": ann_vol_pct,
                "sharpe_ratio": sharpe_ratio,
                "max_drawdown_1y_pct": max_dd_1y_pct,
                "portfolio_summary": trow["portfolio_summary"],
                "data_source_note": trow["data_source_note"],
                "last_updated_utc": trow["last_updated_utc"],
            }
        )

    metrics_df = _apply_composite_scoring(pd.DataFrame(records))
    tri_panel_df = (
        pd.concat(tri_frames, ignore_index=True)
        if tri_frames
        else pd.DataFrame(columns=["trust_id", "date", "close", "dpu_ex_date", "tri"])
    )
    return metrics_df, tri_panel_df


def compute_metrics_dataframe(
    db_path: Path = DB_PATH,
    risk_free_rate: float = RISK_FREE_RATE,
) -> pd.DataFrame:
    """Convenience wrapper returning only the ranked metrics DataFrame."""
    metrics_df, _ = compute_all_metrics(db_path=db_path, risk_free_rate=risk_free_rate)
    return metrics_df


# ---------------------------------------------------------------------------
# Terminal Verification Printer (Table C)
# ---------------------------------------------------------------------------
def _fmt(val: object, spec: str, suffix: str = "") -> str:
    """Format a float value cleanly, rendering NaN as em-dash."""
    if val is None or (isinstance(val, (float, np.floating)) and np.isnan(val)):
        return "—"
    return f"{float(val):{spec}}{suffix}"


def print_metrics_report(metrics_df: pd.DataFrame) -> None:
    """Print Table C — full 13-trust return attribution & composite score summary."""
    header = (
        f"{'Rank':>4} | {'Trust':<18} | {'Price ₹':>8} | {'TTM DPU':>7} | "
        f"{'TTM/Ann Yld':>11} | {'1Y Price':>8} | {'1Y Cash':>8} | "
        f"{'1Y Total':>8} | {'3Y TR CAGR':>10} | {'Prem/Disc':>9} | {'Score':>5}"
    )
    sep = "-" * len(header)
    print("\n" + "=" * len(header))
    print(
        f"TABLE C — FULL 13-TRUST RETURN ATTRIBUTION & COMPOSITE SCORE SUMMARY "
        f"(Rf = {RISK_FREE_RATE * 100:.2f}%)"
    )
    print("=" * len(header))
    print(header)
    print(sep)

    for _, r in metrics_df.iterrows():
        if bool(r["is_partial_ttm"]):
            yld_lbl = f"{float(r['annualized_yield_pct']):.2f}%*"
        else:
            yld_lbl = _fmt(r["ttm_yield_pct"], ".2f", "%")

        print(
            f"{int(r['rank']):>4d} | "
            f"{str(r['short_name']):<18} | "
            f"{_fmt(r['latest_price_inr'], '.2f'):>8} | "
            f"{_fmt(r['ttm_dpu_inr'], '.2f'):>7} | "
            f"{yld_lbl:>11} | "
            f"{_fmt(r['price_return_1y_pct'], '+.1f', '%'):>8} | "
            f"{_fmt(r['cash_dist_return_1y_pct'], '+.1f', '%'):>8} | "
            f"{_fmt(r['tr_1y_cagr_pct'], '+.1f', '%'):>8} | "
            f"{_fmt(r['tr_3y_cagr_pct'], '+.1f', '%'):>10} | "
            f"{_fmt(r['nav_premium_discount_pct'], '+.1f', '%'):>9} | "
            f"{_fmt(r['composite_score'], '.1f'):>5}"
        )

    print(sep)
    partial_rows = metrics_df[metrics_df["is_partial_ttm"]]
    if not partial_rows.empty:
        notes = ", ".join(
            f"{r['short_name']} ({int(r['ttm_dist_count'])}Q realized={float(r['ttm_yield_pct']):.2f}% -> ann={float(r['annualized_yield_pct']):.2f}%)"
            for _, r in partial_rows.iterrows()
        )
        print(f"* Annualized partial-year yield used in Composite Score: {notes}")


def main() -> None:
    """CLI entrypoint for `python -m src.compute_metrics`."""
    metrics_df, _ = compute_all_metrics()
    print_metrics_report(metrics_df)


if __name__ == "__main__":
    main()
