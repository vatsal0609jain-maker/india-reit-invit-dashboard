"""Personal Return & Multi-Tranche Post-Tax XIRR Engine for Indian REITs & InvITs.

Reads historical daily closes and reconciled official NSE distributions
exclusively from `data/reit_invit.db` (zero live network calls) and computes:
- Multi-tranche ex-date eligibility (`purchase_date < ex_date`)
- Exact Indian Business Trust tax treatment (Sec 10(23FC), Sec 115UA, Sec 48
  Capital Repayment Cost-of-Acquisition adjustment, Sec 56(2)(xii) excess cap
  repayment taxation, Sec 111A STCG 20% + cess, Sec 112A LTCG 12.5% + cess)
- Pure-Python/NumPy exact day-count XIRR solver (Newton-Raphson with safe
  bisection bracket fallback — zero SciPy dependency) matching Excel `=XIRR()`
"""

from __future__ import annotations

import math
import sqlite3
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple, Union

import numpy as np
import pandas as pd

from src.compute_metrics import DB_PATH

STCG_RATE = 0.20          # Sec 111A (holding <= 365 days)
LTCG_RATE = 0.125         # Sec 112A (holding > 365 days)
LTCG_EXEMPTION_INR = 125000.0
FY27_DIVIDEND_EXEMPT_START = date(2026, 4, 1)


@dataclass(frozen=True)
class TaxConfig:
    """Configurable Indian REIT/InvIT investor tax assumptions."""

    slab_rate_pct: float = 30.0
    include_cess: bool = True
    dividend_tax_mode: str = "Exempt (FY27 Rule)"
    include_exit_cg_tax: bool = True
    apply_ltcg_exemption: bool = False

    @property
    def cess_multiplier(self) -> float:
        return 1.04 if self.include_cess else 1.0

    @property
    def effective_slab_rate(self) -> float:
        return (self.slab_rate_pct / 100.0) * self.cess_multiplier


def _to_date(val: Union[date, datetime, str, pd.Timestamp]) -> date:
    """Normalize date-like inputs into a Python `datetime.date`."""
    if isinstance(val, pd.Timestamp):
        return val.date()
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    return datetime.strptime(str(val).strip()[:10], "%Y-%m-%d").date()


def _normalize_tax_config(tax_config: Optional[Union[TaxConfig, Dict[str, Any]]]) -> TaxConfig:
    """Accept either a `TaxConfig` dataclass or a plain dictionary."""
    if tax_config is None:
        return TaxConfig()
    if isinstance(tax_config, TaxConfig):
        return tax_config
    return TaxConfig(
        slab_rate_pct=float(tax_config.get("slab_rate_pct", 30.0)),
        include_cess=bool(tax_config.get("include_cess", True)),
        dividend_tax_mode=str(tax_config.get("dividend_tax_mode", "Exempt (FY27 Rule)")),
        include_exit_cg_tax=bool(tax_config.get("include_exit_cg_tax", True)),
        apply_ltcg_exemption=bool(tax_config.get("apply_ltcg_exemption", False)),
    )


def _dividend_tax_rate_for_date(ex_dt: date, cfg: TaxConfig) -> float:
    """Return effective dividend tax rate based on configured dividend tax mode."""
    mode = cfg.dividend_tax_mode.strip().lower()
    if mode.startswith("exempt"):
        return 0.0
    if mode.startswith("taxable"):
        return cfg.effective_slab_rate
    # Auto mode: Taxable pre-Apr 2026 / Exempt FY27+ (from 2026-04-01)
    return 0.0 if ex_dt >= FY27_DIVIDEND_EXEMPT_START else cfg.effective_slab_rate


# ---------------------------------------------------------------------------
# Database Price & Distribution Lookups
# ---------------------------------------------------------------------------
def _load_trust_prices_and_dists(
    trust_id: str,
    db_path: Path = DB_PATH,
    prices_df: Optional[pd.DataFrame] = None,
    dists_df: Optional[pd.DataFrame] = None,
) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """Load daily closes and reconciled distributions for a single `trust_id`."""
    if prices_df is not None and dists_df is not None:
        t_prices = (
            prices_df[prices_df["trust_id"] == trust_id][["date", "close"]]
            .sort_values("date")
            .reset_index(drop=True)
        )
        t_dists = (
            dists_df[dists_df["trust_id"] == trust_id]
            .sort_values("ex_date")
            .reset_index(drop=True)
        )
        return t_prices, t_dists

    with sqlite3.connect(db_path) as conn:
        t_prices = pd.read_sql_query(
            "SELECT date, close FROM daily_prices WHERE trust_id = ? ORDER BY date ASC",
            conn,
            params=(trust_id,),
        )
        t_dists = pd.read_sql_query(
            "SELECT ex_date, amount_inr, interest_inr, dividend_inr, "
            "capital_repayment_inr, other_inr, source "
            "FROM distributions WHERE trust_id = ? ORDER BY ex_date ASC",
            conn,
            params=(trust_id,),
        )
    return t_prices, t_dists


def get_trust_date_bounds(
    trust_id: str,
    db_path: Path = DB_PATH,
    prices_df: Optional[pd.DataFrame] = None,
) -> Tuple[date, date, float]:
    """Return `(earliest_price_date, latest_price_date, latest_close)` for a trust."""
    if prices_df is not None:
        sub = prices_df[prices_df["trust_id"] == trust_id].sort_values("date")
    else:
        with sqlite3.connect(db_path) as conn:
            sub = pd.read_sql_query(
                "SELECT date, close FROM daily_prices WHERE trust_id = ? ORDER BY date ASC",
                conn,
                params=(trust_id,),
            )

    if sub.empty:
        raise ValueError(f"No historical prices found in DB for trust_id={trust_id!r}")

    earliest_dt = _to_date(sub["date"].iloc[0])
    latest_dt = _to_date(sub["date"].iloc[-1])
    latest_close = float(sub["close"].iloc[-1])
    return earliest_dt, latest_dt, latest_close


def get_historical_close(
    trust_id: str,
    target_date: Union[date, datetime, str],
    db_path: Path = DB_PATH,
    prices_df: Optional[pd.DataFrame] = None,
) -> Tuple[date, float]:
    """Return `(matched_trading_date, close_price)` on or immediately before `target_date`.

    If `target_date` precedes the trust's earliest trading date in SQLite,
    returns the earliest available trading date and close cleanly.
    """
    t_dt = _to_date(target_date)
    t_iso = t_dt.isoformat()

    if prices_df is not None:
        sub = prices_df[prices_df["trust_id"] == trust_id].sort_values("date")
        if sub.empty:
            raise ValueError(f"No historical prices found for trust_id={trust_id!r}")
        prior = sub[sub["date"] <= t_iso]
        row = prior.iloc[-1] if not prior.empty else sub.iloc[0]
        return _to_date(row["date"]), round(float(row["close"]), 2)

    with sqlite3.connect(db_path) as conn:
        cur = conn.execute(
            "SELECT date, close FROM daily_prices "
            "WHERE trust_id = ? AND date <= ? ORDER BY date DESC LIMIT 1",
            (trust_id, t_iso),
        )
        row = cur.fetchone()
        if row is None:
            cur = conn.execute(
                "SELECT date, close FROM daily_prices "
                "WHERE trust_id = ? ORDER BY date ASC LIMIT 1",
                (trust_id,),
            )
            row = cur.fetchone()
        if row is None:
            raise ValueError(f"No historical prices found for trust_id={trust_id!r}")
        return _to_date(row[0]), round(float(row[1]), 2)


# ---------------------------------------------------------------------------
# Pure-Python / NumPy Exact XIRR Solver (Zero SciPy Dependency)
# ---------------------------------------------------------------------------
def compute_xirr(
    cash_flows: Sequence[Tuple[date, float]],
    min_span_days: int = 15,
) -> Optional[float]:
    """Solve exact annualized XIRR (%) matching Excel `=XIRR(values, dates)`.

    Solves `SUM(CF_i / (1 + r)^((d_i - d_0) / 365.0)) = 0` via damped
    Newton-Raphson with a guaranteed bisection/secant bracket fallback across
    `[-0.9999, 10.0]`. Returns `None` if holding span < `min_span_days` or
    cash flows do not change sign.
    """
    if len(cash_flows) < 2:
        return None

    ordered = sorted(cash_flows, key=lambda pair: pair[0])
    amounts = np.array([float(cf) for _, cf in ordered], dtype=float)
    if not (np.any(amounts < 0.0) and np.any(amounts > 0.0)):
        return None

    d0 = ordered[0][0]
    span_days = (ordered[-1][0] - d0).days
    if span_days < min_span_days:
        return None

    years = np.array([(dt - d0).days / 365.0 for dt, _ in ordered], dtype=float)

    def npv(rate: float) -> float:
        base = 1.0 + rate
        if base <= 0.0:
            return float("inf")
        # Guard overflow for large rates / exponents
        try:
            vals = amounts / np.power(base, years)
            res = float(np.sum(vals))
            return res if math.isfinite(res) else float("nan")
        except (OverflowError, ZeroDivisionError):
            return float("nan")

    def d_npv(rate: float) -> float:
        base = 1.0 + rate
        if base <= 0.0:
            return float("nan")
        try:
            vals = -years * amounts / np.power(base, years + 1.0)
            res = float(np.sum(vals))
            return res if math.isfinite(res) else float("nan")
        except (OverflowError, ZeroDivisionError):
            return float("nan")

    # 1. Fast Newton-Raphson from multiple institutional starting guesses
    for guess in (0.12, 0.05, 0.25, -0.15, 0.50):
        r = guess
        for _ in range(80):
            f_val = npv(r)
            if math.isnan(f_val):
                break
            if abs(f_val) < 1e-7:
                if -0.9999 <= r <= 10.0:
                    return r * 100.0
                break
            df_val = d_npv(r)
            if math.isnan(df_val) or abs(df_val) < 1e-12:
                break
            step = f_val / df_val
            # Damp large jumps to stay within valid domain
            r_next = r - step
            if r_next <= -0.9999:
                r_next = (r - 0.9999) * 0.5
            elif r_next > 10.0:
                r_next = (r + 10.0) * 0.5
            if abs(r_next - r) < 1e-10 and abs(npv(r_next)) < 1e-5:
                if -0.9999 <= r_next <= 10.0:
                    return r_next * 100.0
            r = r_next

    # 2. Safe Bracketed Bisection Fallback over [-0.9999, 10.0]
    grid = np.concatenate(
        [
            np.linspace(-0.9999, -0.90, 40),
            np.linspace(-0.90, 0.0, 60),
            np.linspace(0.0, 1.0, 100),
            np.linspace(1.0, 10.0, 90),
        ]
    )
    prev_r = float(grid[0])
    prev_f = npv(prev_r)
    bracket: Optional[Tuple[float, float]] = None

    for cand in grid[1:]:
        curr_r = float(cand)
        curr_f = npv(curr_r)
        if not (math.isnan(prev_f) or math.isnan(curr_f)):
            if abs(curr_f) < 1e-7:
                return curr_r * 100.0
            if prev_f * curr_f < 0.0:
                bracket = (prev_r, curr_r)
                break
        prev_r, prev_f = curr_r, curr_f

    if bracket is None:
        return None

    lo, hi = bracket
    f_lo = npv(lo)
    for _ in range(120):
        mid = 0.5 * (lo + hi)
        f_mid = npv(mid)
        if math.isnan(f_mid):
            return None
        if abs(f_mid) < 1e-8 or abs(hi - lo) < 1e-10:
            return mid * 100.0
        if f_lo * f_mid <= 0.0:
            hi = mid
        else:
            lo = mid
            f_lo = f_mid

    return 0.5 * (lo + hi) * 100.0


# ---------------------------------------------------------------------------
# Main Multi-Tranche Personal Return & Post-Tax XIRR Engine
# ---------------------------------------------------------------------------
def calculate_personal_return(
    trust_id: str,
    tranches: Sequence[Dict[str, Any]],
    tax_config: Optional[Union[TaxConfig, Dict[str, Any]]] = None,
    db_path: Path = DB_PATH,
    prices_df: Optional[pd.DataFrame] = None,
    dists_df: Optional[pd.DataFrame] = None,
) -> Dict[str, Any]:
    """Compute multi-tranche portfolio returns, tax drag, and exact Pre/Post-Tax XIRR.

    Args:
        trust_id: Registry key (e.g. `"EMBASSY"`, `"INDIGRID"`).
        tranches: Sequence of `{"purchase_date": date|str, "units": float, "purchase_price": float}`.
        tax_config: `TaxConfig` or dict with Indian REIT/InvIT tax settings.
        db_path: Path to SQLite database (used if `prices_df`/`dists_df` are omitted).
        prices_df: Optional preloaded `daily_prices` DataFrame.
        dists_df: Optional preloaded `distributions` DataFrame.

    Returns:
        Structured dictionary with portfolio totals plus three audit DataFrames:
        `tranche_summary_df`, `distribution_ledger_df`, and `xirr_schedule_df`.
    """
    if not tranches:
        raise ValueError("At least one purchase tranche is required.")

    cfg = _normalize_tax_config(tax_config)
    t_prices, t_dists = _load_trust_prices_and_dists(
        trust_id=trust_id,
        db_path=db_path,
        prices_df=prices_df,
        dists_df=dists_df,
    )
    if t_prices.empty:
        raise ValueError(f"No daily prices found for trust_id={trust_id!r}")

    earliest_price_dt = _to_date(t_prices["date"].iloc[0])
    latest_price_dt = _to_date(t_prices["date"].iloc[-1])
    latest_price_inr = float(t_prices["close"].iloc[-1])

    # 1. Validate & sort purchase tranches chronologically
    clean_tranches: List[Dict[str, Any]] = []
    for raw in tranches:
        p_date = _to_date(raw["purchase_date"])
        units = float(raw["units"])
        price = float(raw["purchase_price"])
        if units <= 0.0:
            raise ValueError(f"Tranche units must be > 0 (got {units}).")
        if price <= 0.0:
            raise ValueError(f"Tranche purchase_price must be > 0 (got {price}).")
        if p_date > latest_price_dt:
            raise ValueError(
                f"Purchase date {p_date} cannot be after latest trading date {latest_price_dt}."
            )
        clean_tranches.append(
            {
                "purchase_date": p_date,
                "units": units,
                "purchase_price": price,
                "invested_inr": units * price,
                "cum_cap_repay_per_u": 0.0,
                "untaxed_cap_repay_per_u": 0.0,
                "gross_cash_inr": 0.0,
                "dist_tax_inr": 0.0,
            }
        )

    clean_tranches.sort(key=lambda t: t["purchase_date"])
    for idx, tr in enumerate(clean_tranches, start=1):
        tr["tranche_num"] = idx

    # Precompute fallback mean tax-split proportions from known NSE/SEBI rows
    # (only used if a legacy pre-NSE yfinance payout lacks component splits)
    known_split = t_dists.dropna(
        subset=["interest_inr", "dividend_inr", "capital_repayment_inr"]
    )
    if not known_split.empty and float(known_split["amount_inr"].sum()) > 0.0:
        denom = float(known_split["amount_inr"].sum())
        fallback_ratios = (
            float(known_split["interest_inr"].sum()) / denom,
            float(known_split["dividend_inr"].sum()) / denom,
            float(known_split["capital_repayment_inr"].sum()) / denom,
            float(known_split["other_inr"].fillna(0.0).sum()) / denom,
        )
    else:
        fallback_ratios = (0.0, 0.0, 0.0, 1.0)

    # 2. Allocate distributions strictly to tranches where purchase_date < ex_date
    ledger_rows: List[Dict[str, Any]] = []
    tot_interest = 0.0
    tot_dividend = 0.0
    tot_cap_repay = 0.0
    tot_other = 0.0
    tot_dist_tax = 0.0

    for _, drow in t_dists.iterrows():
        ex_dt = _to_date(drow["ex_date"])
        if ex_dt > latest_price_dt:
            continue

        eligible = [tr for tr in clean_tranches if tr["purchase_date"] < ex_dt]
        if not eligible:
            continue

        amt_u = float(drow["amount_inr"])
        if pd.notna(drow["interest_inr"]) and pd.notna(drow["dividend_inr"]) and pd.notna(drow["capital_repayment_inr"]):
            int_u = float(drow["interest_inr"])
            div_u = float(drow["dividend_inr"])
            cap_u = float(drow["capital_repayment_inr"])
            oth_u = float(drow["other_inr"]) if pd.notna(drow["other_inr"]) else max(0.0, amt_u - int_u - div_u - cap_u)
        else:
            int_u = amt_u * fallback_ratios[0]
            div_u = amt_u * fallback_ratios[1]
            cap_u = amt_u * fallback_ratios[2]
            oth_u = amt_u * fallback_ratios[3]

        div_rate = _dividend_tax_rate_for_date(ex_dt, cfg)
        row_units = 0.0
        row_int = 0.0
        row_div = 0.0
        row_cap = 0.0
        row_oth = 0.0
        row_tax = 0.0

        for tr in eligible:
            u = tr["units"]
            c_int = u * int_u
            c_div = u * div_u
            c_cap = u * cap_u
            c_oth = u * oth_u
            c_gross = c_int + c_div + c_cap + c_oth

            # Sec 56(2)(xii): excess cumulative capital repayment above buy price taxed at slab
            prev_cum = tr["cum_cap_repay_per_u"]
            new_cum = prev_cum + cap_u
            excess_u = max(0.0, new_cum - tr["purchase_price"]) - max(0.0, prev_cum - tr["purchase_price"])
            untaxed_u = max(0.0, cap_u - excess_u)
            tr["cum_cap_repay_per_u"] = new_cum
            tr["untaxed_cap_repay_per_u"] += untaxed_u

            tax_tr = (
                c_int * cfg.effective_slab_rate
                + c_div * div_rate
                + (excess_u * u) * cfg.effective_slab_rate
            )

            tr["gross_cash_inr"] += c_gross
            tr["dist_tax_inr"] += tax_tr

            row_units += u
            row_int += c_int
            row_div += c_div
            row_cap += c_cap
            row_oth += c_oth
            row_tax += tax_tr

        row_gross = row_int + row_div + row_cap + row_oth
        row_net = row_gross - row_tax

        tot_interest += row_int
        tot_dividend += row_div
        tot_cap_repay += row_cap
        tot_other += row_oth
        tot_dist_tax += row_tax

        ledger_rows.append(
            {
                "ex_date": ex_dt,
                "eligible_units": row_units,
                "dpu_inr": amt_u,
                "interest_inr": row_int,
                "dividend_inr": row_div,
                "cap_repay_inr": row_cap,
                "other_inr": row_oth,
                "gross_cash_flow_inr": row_gross,
                "dist_tax_inr": row_tax,
                "net_cash_flow_inr": row_net,
                "source": str(drow.get("source", "")),
            }
        )

    # 3. Per-Tranche CoA Adjustment (Sec 48) & Hypothetical Exit Capital Gains
    total_stcg = 0.0
    total_ltcg = 0.0
    tranche_rows: List[Dict[str, Any]] = []

    for tr in clean_tranches:
        hold_days = (latest_price_dt - tr["purchase_date"]).days
        gain_type = "LTCG" if hold_days > 365 else "STCG"
        adj_coa_u = max(0.0, tr["purchase_price"] - tr["untaxed_cap_repay_per_u"])
        curr_val = tr["units"] * latest_price_inr
        taxable_cg = (latest_price_inr - adj_coa_u) * tr["units"]
        cap_repay_total = tr["cum_cap_repay_per_u"] * tr["units"]

        if gain_type == "LTCG":
            total_ltcg += taxable_cg
        else:
            total_stcg += taxable_cg

        tr["holding_days"] = hold_days
        tr["gain_type"] = gain_type
        tr["adjusted_coa_per_unit"] = adj_coa_u
        tr["current_value_inr"] = curr_val
        tr["taxable_cg_inr"] = taxable_cg
        tr["cap_repay_received_inr"] = cap_repay_total

    # Indian Income Tax intra-head set-off rules (Sec 70):
    # - STCL can be set off against both STCG and LTCG.
    # - LTCL can ONLY be set off against LTCG (never against STCG).
    if total_stcg < 0.0 and total_ltcg > 0.0:
        net_ltcg = max(0.0, total_ltcg + total_stcg)
        net_stcg = 0.0
    elif total_ltcg < 0.0 and total_stcg > 0.0:
        net_stcg = total_stcg
        net_ltcg = 0.0
    else:
        net_stcg = max(0.0, total_stcg)
        net_ltcg = max(0.0, total_ltcg)

    if cfg.include_exit_cg_tax:
        stcg_tax_inr = net_stcg * STCG_RATE * cfg.cess_multiplier
        ltcg_exemption = LTCG_EXEMPTION_INR if cfg.apply_ltcg_exemption else 0.0
        ltcg_tax_inr = max(0.0, net_ltcg - ltcg_exemption) * LTCG_RATE * cfg.cess_multiplier
        exit_cg_tax_inr = stcg_tax_inr + ltcg_tax_inr
    else:
        stcg_tax_inr = 0.0
        ltcg_tax_inr = 0.0
        exit_cg_tax_inr = 0.0

    # Allocate exit CG tax proportionally across positive-gain tranches in each bucket for display
    pos_stcg_sum = sum(max(0.0, tr["taxable_cg_inr"]) for tr in clean_tranches if tr["gain_type"] == "STCG")
    pos_ltcg_sum = sum(max(0.0, tr["taxable_cg_inr"]) for tr in clean_tranches if tr["gain_type"] == "LTCG")

    for tr in clean_tranches:
        if tr["gain_type"] == "STCG" and pos_stcg_sum > 0.0:
            tr_cg_tax = stcg_tax_inr * (max(0.0, tr["taxable_cg_inr"]) / pos_stcg_sum)
        elif tr["gain_type"] == "LTCG" and pos_ltcg_sum > 0.0:
            tr_cg_tax = ltcg_tax_inr * (max(0.0, tr["taxable_cg_inr"]) / pos_ltcg_sum)
        else:
            tr_cg_tax = 0.0

        tr_net_gain = (
            (tr["current_value_inr"] - tr["invested_inr"])
            + (tr["gross_cash_inr"] - tr["dist_tax_inr"])
            - tr_cg_tax
        )
        tranche_rows.append(
            {
                "tranche_num": tr["tranche_num"],
                "purchase_date": tr["purchase_date"],
                "units": tr["units"],
                "purchase_price_inr": tr["purchase_price"],
                "invested_inr": tr["invested_inr"],
                "cap_repay_per_unit_inr": tr["cum_cap_repay_per_u"],
                "cap_repay_received_inr": tr["cap_repay_received_inr"],
                "adjusted_coa_per_unit_inr": tr["adjusted_coa_per_unit"],
                "holding_days": tr["holding_days"],
                "gain_type": tr["gain_type"],
                "taxable_gain_inr": tr["taxable_cg_inr"],
                "current_value_inr": tr["current_value_inr"],
                "tranche_net_gain_inr": tr_net_gain,
            }
        )

    # 4. Portfolio Totals
    total_units = sum(tr["units"] for tr in clean_tranches)
    total_invested_inr = sum(tr["invested_inr"] for tr in clean_tranches)
    weighted_avg_buy_price = total_invested_inr / total_units
    current_value_inr = total_units * latest_price_inr
    unrealized_price_gain_inr = current_value_inr - total_invested_inr
    unrealized_price_gain_pct = (unrealized_price_gain_inr / total_invested_inr) * 100.0

    gross_cash_flow_inr = tot_interest + tot_dividend + tot_cap_repay + tot_other
    net_cash_flow_inr = gross_cash_flow_inr - tot_dist_tax
    adjusted_cost_basis_inr = sum(tr["adjusted_coa_per_unit"] * tr["units"] for tr in clean_tranches)

    pre_tax_total_return_inr = unrealized_price_gain_inr + gross_cash_flow_inr
    pre_tax_total_return_pct = (pre_tax_total_return_inr / total_invested_inr) * 100.0

    post_tax_total_return_inr = unrealized_price_gain_inr + net_cash_flow_inr - exit_cg_tax_inr
    post_tax_total_return_pct = (post_tax_total_return_inr / total_invested_inr) * 100.0

    holding_days_max = max(tr["holding_days"] for tr in clean_tranches)

    # Effective Yield on Cost (%) = Trust's annualized TTM DPU / investor's weighted avg buy price
    ttm_cutoff = pd.Timestamp(latest_price_dt) - pd.Timedelta(days=365)
    latest_ts = pd.Timestamp(latest_price_dt)
    if not t_dists.empty:
        ex_ts = pd.to_datetime(t_dists["ex_date"])
        ttm_sub = t_dists[(ex_ts > ttm_cutoff) & (ex_ts <= latest_ts)]
        ttm_dpu_unit = float(ttm_sub["amount_inr"].sum())
        ttm_cnt = len(ttm_sub)
    else:
        ttm_dpu_unit = 0.0
        ttm_cnt = 0

    trust_listing_days = (latest_price_dt - earliest_price_dt).days
    if trust_listing_days < 350 and 0 < ttm_cnt < 4:
        ann_dpu_unit = ttm_dpu_unit * (4.0 / float(ttm_cnt))
    else:
        ann_dpu_unit = ttm_dpu_unit
    effective_yield_on_cost_pct = (
        (ann_dpu_unit / weighted_avg_buy_price) * 100.0 if weighted_avg_buy_price > 0.0 else 0.0
    )

    # 5. Chronological XIRR Schedule & Exact Pre/Post-Tax XIRR
    xirr_events: List[Dict[str, Any]] = []
    for tr in clean_tranches:
        xirr_events.append(
            {
                "date": tr["purchase_date"],
                "event_order": 0,
                "event_type": "Purchase",
                "description": f"Tranche {tr['tranche_num']}: Buy {tr['units']:g} units @ ₹{tr['purchase_price']:,.2f}",
                "pre_tax_cf_inr": -tr["invested_inr"],
                "post_tax_cf_inr": -tr["invested_inr"],
                "dist_tax_inr": 0.0,
                "eligible_units": tr["units"],
            }
        )

    for lr in ledger_rows:
        xirr_events.append(
            {
                "date": lr["ex_date"],
                "event_order": 1,
                "event_type": "Distribution",
                "description": f"Distribution: ₹{lr['dpu_inr']:.3f}/unit × {lr['eligible_units']:g} units",
                "pre_tax_cf_inr": lr["gross_cash_flow_inr"],
                "post_tax_cf_inr": lr["net_cash_flow_inr"],
                "dist_tax_inr": lr["dist_tax_inr"],
                "eligible_units": lr["eligible_units"],
            }
        )

    xirr_events.append(
        {
            "date": latest_price_dt,
            "event_order": 2,
            "event_type": "Terminal Valuation",
            "description": f"Mark-to-Market: {total_units:g} units @ ₹{latest_price_inr:,.2f}"
            + (f" (less Exit CG Tax ₹{exit_cg_tax_inr:,.0f})" if exit_cg_tax_inr > 0 else ""),
            "pre_tax_cf_inr": current_value_inr,
            "post_tax_cf_inr": current_value_inr - exit_cg_tax_inr,
            "dist_tax_inr": 0.0,
            "eligible_units": total_units,
        }
    )

    xirr_events.sort(key=lambda e: (e["date"], e["event_order"]))
    xirr_schedule_df = pd.DataFrame(
        [
            {
                "date": e["date"],
                "event_type": e["event_type"],
                "description": e["description"],
                "pre_tax_cf_inr": e["pre_tax_cf_inr"],
                "post_tax_cf_inr": e["post_tax_cf_inr"],
                "dist_tax_inr": e["dist_tax_inr"],
                "eligible_units": e["eligible_units"],
            }
            for e in xirr_events
        ]
    )

    pre_tax_cfs = [(e["date"], e["pre_tax_cf_inr"]) for e in xirr_events]
    post_tax_cfs = [(e["date"], e["post_tax_cf_inr"]) for e in xirr_events]

    pre_tax_xirr_pct = compute_xirr(pre_tax_cfs)
    post_tax_xirr_pct = compute_xirr(post_tax_cfs)

    tranche_summary_df = pd.DataFrame(tranche_rows)
    distribution_ledger_df = (
        pd.DataFrame(ledger_rows)
        if ledger_rows
        else pd.DataFrame(
            columns=[
                "ex_date",
                "eligible_units",
                "dpu_inr",
                "interest_inr",
                "dividend_inr",
                "cap_repay_inr",
                "other_inr",
                "gross_cash_flow_inr",
                "dist_tax_inr",
                "net_cash_flow_inr",
                "source",
            ]
        )
    )

    return {
        "trust_id": trust_id,
        "latest_price_date": latest_price_dt,
        "latest_price_inr": latest_price_inr,
        "total_units": total_units,
        "weighted_avg_buy_price": weighted_avg_buy_price,
        "total_invested_inr": total_invested_inr,
        "current_value_inr": current_value_inr,
        "unrealized_price_gain_inr": unrealized_price_gain_inr,
        "unrealized_price_gain_pct": unrealized_price_gain_pct,
        "gross_cash_flow_inr": gross_cash_flow_inr,
        "interest_earned_inr": tot_interest,
        "dividend_earned_inr": tot_dividend,
        "cap_repay_earned_inr": tot_cap_repay,
        "other_earned_inr": tot_other,
        "distribution_tax_inr": tot_dist_tax,
        "net_cash_flow_inr": net_cash_flow_inr,
        "adjusted_cost_basis_inr": adjusted_cost_basis_inr,
        "stcg_inr": total_stcg,
        "ltcg_inr": total_ltcg,
        "net_stcg_inr": net_stcg,
        "net_ltcg_inr": net_ltcg,
        "stcg_tax_inr": stcg_tax_inr,
        "ltcg_tax_inr": ltcg_tax_inr,
        "exit_cg_tax_inr": exit_cg_tax_inr,
        "pre_tax_total_return_inr": pre_tax_total_return_inr,
        "pre_tax_total_return_pct": pre_tax_total_return_pct,
        "post_tax_total_return_inr": post_tax_total_return_inr,
        "post_tax_total_return_pct": post_tax_total_return_pct,
        "pre_tax_xirr_pct": pre_tax_xirr_pct,
        "post_tax_xirr_pct": post_tax_xirr_pct,
        "holding_days_max": holding_days_max,
        "effective_yield_on_cost_pct": effective_yield_on_cost_pct,
        "tranche_summary_df": tranche_summary_df,
        "distribution_ledger_df": distribution_ledger_df,
        "xirr_schedule_df": xirr_schedule_df,
    }
