"""Safe incremental & full SQLite ingestion pipeline for Listed Indian REITs & InvITs.

Features:
- Supports `--mode daily` (default, fast 30-day incremental upsert for GitHub Actions
  and on-demand UI refreshes) and `--mode full` (5-year full backfill upsert).
- NEVER drops, truncates, or wipes existing rows in `daily_prices` or `distributions`.
  Uses `INSERT OR REPLACE` for `daily_prices` and a strict non-destructive priority
  upsert for `distributions` so existing `nse_corp_actions` rows are NEVER overwritten
  by lower-priority `yfinance` or `trust_profiles` records within +/-10 days.
- Handles thinly traded and NSE-fallback trusts (`CAPINVIT`, `NHIT`, `BAGMANE`, `KRT`,
  `CUBEINVIT`, `INDUSINVIT`) by probing all `yfinance` candidates (including `.BO`
  BSE codes) AND NSE's historical API when reachable, failing gracefully on cloud
  HTTP 403 / timeout without crashing or losing historical rows.
- Enforces pre-commit row-count guardrails (`daily_prices`, `distributions`, and
  `nse_corp_actions` counts must NEVER decrease) before committing to SQLite.

Run via:
    python -m src.fetch_data --mode daily
    python -m src.fetch_data --mode full
"""

from __future__ import annotations

import argparse
import json
import logging
import sqlite3
import sys
import time
from dataclasses import dataclass
from datetime import date, datetime, timedelta, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd
import requests
import yfinance as yf

from src.fetch_nse_distributions import (
    NSEDistributionRecord,
    create_nse_session,
    fetch_nse_distributions_for_symbol,
)
from src.universe import TrustRegistryEntry, get_universe

# ---------------------------------------------------------------------------
# Paths & Constants
# ---------------------------------------------------------------------------
PROJECT_ROOT = Path(__file__).resolve().parent.parent
DATA_DIR = PROJECT_ROOT / "data"
PROFILES_PATH = DATA_DIR / "trust_profiles.json"
DB_PATH = DATA_DIR / "reit_invit.db"

LOOKBACK_YEARS = 5
DAILY_LOOKBACK_DAYS = 35
DEDUP_WINDOW_DAYS = 10
MIN_YF_ROWS_BEFORE_NSE_FALLBACK = 20
MIN_HEALTHY_TRADING_DAYS = 60
NS_OVER_BO_ROW_TOLERANCE = 0.90  # Prefer .NS if >= 90% of max candidate row count

THIN_OR_FALLBACK_TRUST_IDS = frozenset(
    {"CAPINVIT", "NHIT", "BAGMANE", "KRT", "CUBEINVIT", "INDUSINVIT"}
)

DIST_SOURCE_PRIORITY: Dict[str, int] = {
    "nse_corp_actions": 3,
    "trust_profiles": 2,
    "yfinance": 1,
}

NSE_HIST_ENDPOINTS = (
    "https://www.nseindia.com/api/historicalOR/cm/equity",
    "https://www.nseindia.com/api/historical/cm/equity",
)

REQUIRED_PROFILE_FIELDS = {
    "trust_id",
    "name",
    "short_name",
    "nse_symbol",
    "bse_code",
    "category",
    "sub_sector",
    "sponsor",
    "listing_date",
    "published_nav_inr",
    "nav_as_of_date",
    "net_debt_to_gav_pct",
    "credit_rating",
    "operational_metric_label",
    "operational_metric_value",
    "wale_years",
    "portfolio_summary",
    "quarterly_distributions",
    "data_source_note",
}

REQUIRED_DIST_FIELDS = {
    "quarter",
    "ex_date",
    "total_dpu_inr",
    "interest_inr",
    "dividend_inr",
    "capital_repayment_inr",
    "other_inr",
}

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)-7s | %(message)s",
    datefmt="%H:%M:%S",
)
logger = logging.getLogger("fetch_data")


@dataclass
class TrustIngestionResult:
    """Audit summary of ticker resolution, incremental delta, and distribution counts."""

    trust_id: str
    name: str
    short_name: str
    primary_ticker: str
    active_ticker: Optional[str]
    ticker_status: str  # ACTIVE | FALLBACK | UNRESOLVED
    history_df: pd.DataFrame
    yf_dividends: List[Tuple[str, float]]
    price_row_count: int
    earliest_date: Optional[str]
    latest_date: Optional[str]
    latest_price_inr: Optional[float] = None
    prev_latest_date: Optional[str] = None
    prev_latest_price_inr: Optional[float] = None
    rows_added: int = 0
    fetch_succeeded: bool = False
    nse_dist_count: int = 0
    json_dist_count: int = 0
    yf_dist_count: int = 0
    total_dist_count: int = 0


# ---------------------------------------------------------------------------
# Profile Loading & Schema Validation
# ---------------------------------------------------------------------------
def load_and_validate_profiles(
    profiles_path: Path = PROFILES_PATH,
) -> Dict[str, Dict[str, Any]]:
    """Load `data/trust_profiles.json` and enforce schema and tax-split invariants."""
    if not profiles_path.exists():
        raise FileNotFoundError(f"Missing curated profiles file: {profiles_path}")

    with profiles_path.open("r", encoding="utf-8") as f:
        profiles: Dict[str, Dict[str, Any]] = json.load(f)

    universe_ids = {entry.trust_id for entry in get_universe()}
    missing_trusts = universe_ids - set(profiles.keys())
    if missing_trusts:
        raise ValueError(
            f"trust_profiles.json missing universe trust_ids: {sorted(missing_trusts)}"
        )

    for trust_id, record in profiles.items():
        missing_fields = REQUIRED_PROFILE_FIELDS - set(record.keys())
        if missing_fields:
            raise ValueError(
                f"Profile '{trust_id}' missing required fields: {sorted(missing_fields)}"
            )
        if record["trust_id"] != trust_id:
            raise ValueError(
                f"Key/trust_id mismatch: key='{trust_id}', trust_id='{record['trust_id']}'"
            )
        if record["category"] not in {"REIT", "InvIT"}:
            raise ValueError(
                f"Invalid category for '{trust_id}': {record['category']!r}"
            )
        if record["category"] == "InvIT" and record["wale_years"] is not None:
            raise ValueError(f"InvIT '{trust_id}' must have wale_years=null")

        seen_ex_dates: set[str] = set()
        for dist in record["quarterly_distributions"]:
            missing_d = REQUIRED_DIST_FIELDS - set(dist.keys())
            if missing_d:
                raise ValueError(
                    f"Distribution in '{trust_id}' missing fields: {sorted(missing_d)}"
                )
            datetime.strptime(dist["ex_date"], "%Y-%m-%d")
            if dist["ex_date"] in seen_ex_dates:
                raise ValueError(
                    f"Duplicate ex_date {dist['ex_date']} in '{trust_id}' JSON profile"
                )
            seen_ex_dates.add(dist["ex_date"])

            total = float(dist["total_dpu_inr"])
            comp_sum = (
                float(dist["interest_inr"])
                + float(dist["dividend_inr"])
                + float(dist["capital_repayment_inr"])
                + float(dist["other_inr"])
            )
            if abs(total - comp_sum) > 1e-4:
                raise ValueError(
                    f"Tax split mismatch for '{trust_id}' {dist['quarter']}: "
                    f"components sum to {comp_sum:.4f} vs total_dpu_inr={total:.4f}"
                )

    logger.info("Validated trust_profiles.json for %d trusts.", len(profiles))
    return profiles


# ---------------------------------------------------------------------------
# SQLite Schema Initialization & Idempotent Column Migration
# ---------------------------------------------------------------------------
def init_db(conn: sqlite3.Connection) -> None:
    """Create normalized SQLite tables and apply idempotent column migrations."""
    conn.execute("PRAGMA foreign_keys = ON;")
    conn.executescript(
        """
        CREATE TABLE IF NOT EXISTS trusts (
            trust_id TEXT PRIMARY KEY,
            name TEXT NOT NULL,
            short_name TEXT NOT NULL,
            nse_symbol TEXT NOT NULL,
            bse_code TEXT NOT NULL,
            category TEXT NOT NULL,
            sub_sector TEXT NOT NULL,
            sponsor TEXT,
            listing_date TEXT,
            published_nav_inr REAL,
            nav_as_of_date TEXT,
            net_debt_to_gav_pct REAL,
            credit_rating TEXT,
            operational_metric_label TEXT,
            operational_metric_value REAL,
            wale_years REAL,
            portfolio_summary TEXT,
            data_source_note TEXT,
            primary_ticker TEXT NOT NULL,
            active_ticker TEXT,
            ticker_status TEXT NOT NULL,
            price_row_count INTEGER NOT NULL DEFAULT 0,
            earliest_price_date TEXT,
            latest_price_date TEXT,
            last_updated_utc TEXT NOT NULL
        );

        CREATE TABLE IF NOT EXISTS daily_prices (
            trust_id TEXT NOT NULL,
            date TEXT NOT NULL,
            open REAL,
            high REAL,
            low REAL,
            close REAL NOT NULL,
            adj_close REAL,
            volume INTEGER,
            PRIMARY KEY (trust_id, date),
            FOREIGN KEY (trust_id) REFERENCES trusts(trust_id) ON DELETE CASCADE
        );

        CREATE INDEX IF NOT EXISTS idx_daily_prices_trust_date
            ON daily_prices (trust_id, date);

        CREATE TABLE IF NOT EXISTS distributions (
            trust_id TEXT NOT NULL,
            ex_date TEXT NOT NULL,
            amount_inr REAL NOT NULL,
            interest_inr REAL,
            dividend_inr REAL,
            capital_repayment_inr REAL,
            other_inr REAL,
            quarter TEXT,
            record_date TEXT,
            raw_disclosure_text TEXT,
            source TEXT NOT NULL,
            PRIMARY KEY (trust_id, ex_date),
            FOREIGN KEY (trust_id) REFERENCES trusts(trust_id) ON DELETE CASCADE
        );

        CREATE INDEX IF NOT EXISTS idx_distributions_trust_exdate
            ON distributions (trust_id, ex_date);
        """
    )

    existing_cols = {
        row[1] for row in conn.execute("PRAGMA table_info(distributions)").fetchall()
    }
    if "record_date" not in existing_cols:
        conn.execute("ALTER TABLE distributions ADD COLUMN record_date TEXT;")
    if "raw_disclosure_text" not in existing_cols:
        conn.execute("ALTER TABLE distributions ADD COLUMN raw_disclosure_text TEXT;")

    conn.commit()


# ---------------------------------------------------------------------------
# Yahoo Finance Probing & NSE Historical Equity Fallback
# ---------------------------------------------------------------------------
def _clean_yf_history_df(
    hist: Optional[pd.DataFrame],
) -> Tuple[pd.DataFrame, List[Tuple[str, float]]]:
    """Normalize a yfinance history DataFrame into clean OHLCV rows and dividends."""
    if hist is None or hist.empty or "Close" not in hist.columns:
        return pd.DataFrame(), []

    df = hist.copy()
    idx = pd.to_datetime(df.index)
    if getattr(idx, "tz", None) is not None:
        idx = idx.tz_localize(None)
    df["date"] = idx.strftime("%Y-%m-%d")

    df = df.dropna(subset=["Close"])
    df = df[df["Close"] > 0]
    df = df.drop_duplicates(subset=["date"], keep="last").sort_values("date")

    if df.empty:
        return pd.DataFrame(), []

    yf_divs: List[Tuple[str, float]] = []
    if "Dividends" in df.columns:
        div_rows = df[df["Dividends"].fillna(0.0) > 0.0]
        for _, row in div_rows.iterrows():
            yf_divs.append((str(row["date"]), round(float(row["Dividends"]), 6)))

    if "Adj Close" not in df.columns:
        df["Adj Close"] = df["Close"]
    for col in ("Open", "High", "Low", "Volume"):
        if col not in df.columns:
            df[col] = None

    clean_df = df[
        ["date", "Open", "High", "Low", "Close", "Adj Close", "Volume"]
    ].rename(
        columns={
            "Open": "open",
            "High": "high",
            "Low": "low",
            "Close": "close",
            "Adj Close": "adj_close",
            "Volume": "volume",
        }
    )
    return clean_df.reset_index(drop=True), yf_divs


def _fetch_single_yf_ticker(
    symbol: str,
    start_str: Optional[str] = None,
    end_str: Optional[str] = None,
    period: Optional[str] = None,
) -> Tuple[pd.DataFrame, List[Tuple[str, float]]]:
    """Fetch daily OHLCV (`auto_adjust=False`) and dividends for one Yahoo symbol."""
    try:
        ticker = yf.Ticker(symbol)
        if period is not None:
            hist = ticker.history(
                period=period,
                interval="1d",
                auto_adjust=False,
                actions=True,
            )
            clean_df, yf_divs = _clean_yf_history_df(hist)
            if not clean_df.empty:
                return clean_df, yf_divs
            # Fallback to explicit date bounds if period query returned empty (common on .BO)
            if start_str is None or end_str is None:
                return pd.DataFrame(), []
        hist = ticker.history(
            start=start_str,
            end=end_str,
            interval="1d",
            auto_adjust=False,
            actions=True,
        )
    except Exception as exc:
        logger.debug("Ticker probe failed for %s: %s", symbol, exc)
        return pd.DataFrame(), []

    return _clean_yf_history_df(hist)


def _fetch_nse_historical_prices(
    nse_symbol: str,
    nse_series: str,
    start_dt: date,
    end_dt: date,
    session: requests.Session,
    max_chunks: int = 24,
    polite_delay_sec: float = 0.45,
) -> Tuple[pd.DataFrame, bool]:
    """Fallback fetcher pulling daily OHLCV directly from NSE historical equity API.

    Returns `(df, blocked_or_errored)` where `blocked_or_errored` is `True` if
    NSE returned HTTP 403/401 or timed out on every endpoint attempt, allowing
    callers to log a clear warning and preserve existing SQLite rows gracefully.
    """
    collected: Dict[str, Dict[str, Any]] = {}
    chunk_end = end_dt
    consecutive_empty = 0
    saw_block_or_timeout = False
    saw_200 = False

    for chunk_idx in range(max_chunks):
        if chunk_end < start_dt or consecutive_empty >= 2:
            break
        if chunk_idx > 0:
            time.sleep(polite_delay_sec)

        chunk_start = max(start_dt, chunk_end - timedelta(days=360))
        from_param = chunk_start.strftime("%d-%m-%Y")
        to_param = chunk_end.strftime("%d-%m-%Y")
        rows: List[Dict[str, Any]] = []

        for endpoint in NSE_HIST_ENDPOINTS:
            url = (
                f"{endpoint}?symbol={nse_symbol}"
                f"&series=[%22{nse_series}%22]&from={from_param}&to={to_param}"
            )
            try:
                resp = session.get(url, timeout=10.0)
                if resp.status_code in (401, 403, 429):
                    saw_block_or_timeout = True
                    continue
                if resp.status_code != 200:
                    continue
                saw_200 = True
                if not resp.text.lstrip().startswith("{"):
                    continue
                payload = resp.json()
                data = payload.get("data", [])
                if isinstance(data, list) and data:
                    rows = data
                    break
            except (requests.RequestException, ValueError):
                saw_block_or_timeout = True
                continue

        if not rows:
            if saw_block_or_timeout and not saw_200:
                # Fast-fail when cloud IP is blocked by NSE WAF
                break
            consecutive_empty += 1
            chunk_end = chunk_start - timedelta(days=1)
            continue

        consecutive_empty = 0
        earliest_in_chunk: Optional[date] = None
        new_rows_added = 0
        for item in rows:
            dt_str = str(item.get("CH_TIMESTAMP") or "").strip()[:10]
            if not dt_str:
                continue
            try:
                row_dt = datetime.strptime(dt_str, "%Y-%m-%d").date()
            except ValueError:
                continue

            close_val = item.get("CH_CLOSING_PRICE")
            if close_val is None or float(close_val) <= 0.0:
                continue

            if earliest_in_chunk is None or row_dt < earliest_in_chunk:
                earliest_in_chunk = row_dt

            if dt_str not in collected:
                new_rows_added += 1
                collected[dt_str] = {
                    "date": dt_str,
                    "open": float(item["CH_OPENING_PRICE"])
                    if item.get("CH_OPENING_PRICE") is not None
                    else float(close_val),
                    "high": float(item["CH_TRADE_HIGH_PRICE"])
                    if item.get("CH_TRADE_HIGH_PRICE") is not None
                    else float(close_val),
                    "low": float(item["CH_TRADE_LOW_PRICE"])
                    if item.get("CH_TRADE_LOW_PRICE") is not None
                    else float(close_val),
                    "close": float(close_val),
                    "adj_close": float(close_val),
                    "volume": int(item["CH_TOT_TRADED_QTY"])
                    if item.get("CH_TOT_TRADED_QTY") is not None
                    else 0,
                }

        if earliest_in_chunk is None or new_rows_added == 0:
            chunk_end = chunk_start - timedelta(days=1)
        elif len(rows) < 65:
            chunk_end = chunk_start - timedelta(days=1)
        else:
            chunk_end = earliest_in_chunk - timedelta(days=1)

    blocked = saw_block_or_timeout and not saw_200 and not collected
    if not collected:
        return pd.DataFrame(), blocked

    df = pd.DataFrame(collected.values()).sort_values("date").reset_index(drop=True)
    return df, False


def _resolve_daily_prices(
    entry: TrustRegistryEntry,
    today: date,
    nse_session: requests.Session,
    nse_blocked: bool,
    prev_state: Dict[str, Any],
) -> Tuple[Optional[str], str, pd.DataFrame, List[Tuple[str, float]], bool]:
    """Fetch last ~30 days of daily prices for one trust in safe incremental mode.

    Returns `(resolved_ticker, ticker_status, fetched_df, yf_dividends, nse_blocked)`.
    """
    start_dt = today - timedelta(days=DAILY_LOOKBACK_DAYS)
    start_str = start_dt.isoformat()
    end_str = (today + timedelta(days=2)).isoformat()
    fresh_cutoff = (today - timedelta(days=4)).isoformat()

    prev_ticker: Optional[str] = prev_state.get("active_ticker")
    prev_latest: Optional[str] = prev_state.get("latest_price_date")
    is_thin_or_fallback = entry.trust_id in THIN_OR_FALLBACK_TRUST_IDS

    # Ordered deduplicated candidate list: try known working yfinance active_ticker first
    candidates_to_try: List[str] = []
    if prev_ticker and "(NSE)" not in prev_ticker:
        candidates_to_try.append(prev_ticker)
    for sym in entry.candidate_tickers:
        if sym not in candidates_to_try:
            candidates_to_try.append(sym)

    found: List[Tuple[str, pd.DataFrame, List[Tuple[str, float]]]] = []

    if not is_thin_or_fallback and candidates_to_try:
        # Fast path for liquid NSE primary trusts: probe active_ticker first
        first_sym = candidates_to_try[0]
        df0, divs0 = _fetch_single_yf_ticker(
            first_sym, start_str=start_str, end_str=end_str, period="1mo"
        )
        if not df0.empty:
            found.append((first_sym, df0, divs0))
            latest0 = str(df0["date"].iloc[-1])
            is_fresh = latest0 >= fresh_cutoff and (
                prev_latest is None or latest0 >= prev_latest
            )
            if is_fresh:
                status = "ACTIVE" if first_sym == entry.primary_ticker else "FALLBACK"
                return first_sym, status, df0, divs0, nse_blocked

        # Otherwise probe remaining fallback candidates
        for sym in candidates_to_try[1:]:
            df_c, divs_c = _fetch_single_yf_ticker(
                sym, start_str=start_str, end_str=end_str, period="1mo"
            )
            if not df_c.empty:
                found.append((sym, df_c, divs_c))
    else:
        # Thinly traded or NSE-fallback trusts: evaluate ALL yfinance candidates
        # (including BSE codes 544338.BO, 543385.BO, 544758.BO, 544481.BO, 543899.BO, 544137.BO)
        for sym in candidates_to_try:
            df_c, divs_c = _fetch_single_yf_ticker(
                sym, start_str=start_str, end_str=end_str, period="1mo"
            )
            if not df_c.empty:
                found.append((sym, df_c, divs_c))

    best_sym: Optional[str] = None
    best_df = pd.DataFrame()
    best_divs: List[Tuple[str, float]] = []

    if found:
        # Prefer multi-day history (>=5 rows) over 1-2 row stubs; then freshest date,
        # then .NS preference, then highest row count.
        best_sym, best_df, best_divs = max(
            found,
            key=lambda item: (
                1 if len(item[1]) >= 5 else 0,
                str(item[1]["date"].iloc[-1]),
                1 if item[0].endswith(".NS") else 0,
                len(item[1]),
            ),
        )

    best_latest = str(best_df["date"].iloc[-1]) if not best_df.empty else None
    need_nse_check = (
        not nse_blocked
        and (
            is_thin_or_fallback
            or best_df.empty
            or len(best_df) < 5
            or (best_latest is not None and best_latest < fresh_cutoff)
            or (prev_ticker is not None and "(NSE)" in prev_ticker)
        )
    )

    if need_nse_check:
        nse_df, blocked = _fetch_nse_historical_prices(
            nse_symbol=entry.nse_symbol,
            nse_series=entry.nse_series,
            start_dt=start_dt,
            end_dt=today,
            session=nse_session,
            max_chunks=2,
            polite_delay_sec=0.35,
        )
        if blocked:
            nse_blocked = True
            logger.warning(
                "NSE historical API returned HTTP 403/timeout for %s (common on cloud runners); "
                "preserving existing DB rows and using yfinance candidates where available.",
                entry.trust_id,
            )
        elif not nse_df.empty:
            nse_latest = str(nse_df["date"].iloc[-1])
            nse_is_deeper = len(nse_df) >= 5 and len(best_df) < 5
            prefer_nse = (
                best_df.empty
                or nse_is_deeper
                or nse_latest > (best_latest or "")
                or (
                    nse_latest == best_latest
                    and prev_ticker is not None
                    and "(NSE)" in prev_ticker
                )
            )
            if prefer_nse:
                merged_df = nse_df.copy()
                # If a yfinance candidate has an even newer trading day than NSE EOD, append it
                if not best_df.empty:
                    newer_yf = best_df[best_df["date"] > nse_latest]
                    if not newer_yf.empty:
                        merged_df = (
                            pd.concat([merged_df, newer_yf], ignore_index=True)
                            .drop_duplicates(subset=["date"], keep="last")
                            .sort_values("date")
                            .reset_index(drop=True)
                        )
                best_sym = f"{entry.nse_symbol}.NS (NSE)"
                best_df = merged_df
                logger.info(
                    "  NSE historical API fetched %d recent row(s) for %s (latest %s).",
                    len(best_df),
                    entry.trust_id,
                    best_df["date"].iloc[-1],
                )

    if best_df.empty or best_sym is None:
        return (
            prev_ticker,
            str(prev_state.get("ticker_status") or "UNRESOLVED"),
            pd.DataFrame(),
            [],
            nse_blocked,
        )

    # Do not replace a known multi-day active_ticker (e.g. CAPINVIT.NS (NSE)) with a 1-row stub
    if len(best_df) < 5 and prev_ticker:
        best_sym = prev_ticker

    status = "ACTIVE" if best_sym == entry.primary_ticker else "FALLBACK"
    return best_sym, status, best_df, best_divs, nse_blocked


def _resolve_full_prices(
    entry: TrustRegistryEntry,
    start_dt: date,
    end_dt: date,
    nse_session: requests.Session,
    nse_blocked: bool,
) -> Tuple[Optional[str], str, pd.DataFrame, List[Tuple[str, float]], bool]:
    """Evaluate ALL candidate tickers over 5Y lookback and pick deepest valid history."""
    start_str = start_dt.isoformat()
    end_str = (end_dt + timedelta(days=2)).isoformat()

    candidates: List[Tuple[str, pd.DataFrame, List[Tuple[str, float]]]] = []
    for sym in entry.candidate_tickers:
        df, divs = _fetch_single_yf_ticker(sym, start_str=start_str, end_str=end_str)
        if not df.empty:
            candidates.append((sym, df, divs))

    best_sym: Optional[str] = None
    best_df = pd.DataFrame()
    best_divs: List[Tuple[str, float]] = []

    if candidates:
        max_rows = max(len(df) for _, df, _ in candidates)
        comparable = [
            item
            for item in candidates
            if len(item[1]) >= int(max_rows * NS_OVER_BO_ROW_TOLERANCE)
        ]
        best_sym, best_df, best_divs = max(
            comparable,
            key=lambda item: (
                1 if item[0].endswith(".NS") else 0,
                len(item[1]),
                str(item[1]["date"].iloc[-1]),
            ),
        )

    if len(best_df) < MIN_YF_ROWS_BEFORE_NSE_FALLBACK and not nse_blocked:
        logger.info(
            "  yfinance returned only %d row(s) for %s; querying NSE historical API (%s/%s)...",
            len(best_df),
            entry.trust_id,
            entry.nse_symbol,
            entry.nse_series,
        )
        nse_hist_df, blocked = _fetch_nse_historical_prices(
            nse_symbol=entry.nse_symbol,
            nse_series=entry.nse_series,
            start_dt=start_dt,
            end_dt=end_dt,
            session=nse_session,
        )
        if blocked:
            nse_blocked = True
            logger.warning(
                "NSE historical API blocked/timed out for %s; keeping yfinance/existing data.",
                entry.trust_id,
            )
        elif len(nse_hist_df) > len(best_df):
            best_sym = f"{entry.nse_symbol}.NS (NSE)"
            best_df = nse_hist_df
            logger.info(
                "  NSE historical API recovered %d daily rows for %s (%s .. %s).",
                len(best_df),
                entry.trust_id,
                best_df["date"].iloc[0],
                best_df["date"].iloc[-1],
            )

    if best_df.empty or best_sym is None:
        return None, "UNRESOLVED", pd.DataFrame(), [], nse_blocked

    status = "ACTIVE" if best_sym == entry.primary_ticker else "FALLBACK"
    return best_sym, status, best_df, best_divs, nse_blocked


# ---------------------------------------------------------------------------
# 3-Tier Distribution Reconciliation Waterfall (+/-10-day Ex-Date Window)
# ---------------------------------------------------------------------------
def reconcile_distributions_3tier(
    trust_id: str,
    nse_records: List[NSEDistributionRecord],
    json_distributions: List[Dict[str, Any]],
    yf_dividends: List[Tuple[str, float]],
    dedup_window_days: int = DEDUP_WINDOW_DAYS,
) -> Tuple[List[Dict[str, Any]], Dict[str, int]]:
    """Reconcile candidate distributions using strict 3-tier waterfall priority:

    1. Priority 1: Official NSE Corporate Actions API (`source = "nse_corp_actions"`).
    2. Priority 2: Curated `trust_profiles.json` (`source = "trust_profiles"`).
    3. Priority 3: `yfinance` `.dividends` (`source = "yfinance"`).
    """
    reconciled: List[Dict[str, Any]] = []
    accepted_dates: List[date] = []
    counts = {"nse_corp_actions": 0, "trust_profiles": 0, "yfinance": 0}

    json_parsed: List[Tuple[date, Dict[str, Any]]] = [
        (datetime.strptime(item["ex_date"], "%Y-%m-%d").date(), item)
        for item in json_distributions
    ]

    # --- Tier 1: Official NSE Corporate Actions API ---
    for rec in sorted(nse_records, key=lambda r: r.ex_date):
        ex_dt = datetime.strptime(rec.ex_date, "%Y-%m-%d").date()
        matched_quarter: Optional[str] = None
        for j_dt, j_item in json_parsed:
            if abs((ex_dt - j_dt).days) <= dedup_window_days:
                matched_quarter = str(j_item["quarter"])
                break

        reconciled.append(
            {
                "trust_id": trust_id,
                "ex_date": rec.ex_date,
                "amount_inr": round(float(rec.total_dpu_inr), 6),
                "interest_inr": rec.interest_inr,
                "dividend_inr": rec.dividend_inr,
                "capital_repayment_inr": rec.capital_repayment_inr,
                "other_inr": rec.other_inr,
                "quarter": matched_quarter,
                "record_date": rec.record_date,
                "raw_disclosure_text": rec.raw_disclosure_text,
                "source": "nse_corp_actions",
            }
        )
        accepted_dates.append(ex_dt)
        counts["nse_corp_actions"] += 1

    # --- Tier 2: Curated trust_profiles.json ---
    for j_dt, item in sorted(json_parsed, key=lambda pair: pair[0]):
        if any(abs((j_dt - a_dt).days) <= dedup_window_days for a_dt in accepted_dates):
            continue
        reconciled.append(
            {
                "trust_id": trust_id,
                "ex_date": item["ex_date"],
                "amount_inr": round(float(item["total_dpu_inr"]), 6),
                "interest_inr": round(float(item["interest_inr"]), 6),
                "dividend_inr": round(float(item["dividend_inr"]), 6),
                "capital_repayment_inr": round(float(item["capital_repayment_inr"]), 6),
                "other_inr": round(float(item["other_inr"]), 6),
                "quarter": item["quarter"],
                "record_date": None,
                "raw_disclosure_text": None,
                "source": "trust_profiles",
            }
        )
        accepted_dates.append(j_dt)
        counts["trust_profiles"] += 1

    # --- Tier 3: yfinance .dividends ---
    for yf_ex_str, yf_amt in sorted(yf_dividends, key=lambda pair: pair[0]):
        if yf_amt <= 0.0:
            continue
        yf_dt = datetime.strptime(yf_ex_str, "%Y-%m-%d").date()
        if any(abs((yf_dt - a_dt).days) <= dedup_window_days for a_dt in accepted_dates):
            continue
        reconciled.append(
            {
                "trust_id": trust_id,
                "ex_date": yf_ex_str,
                "amount_inr": round(float(yf_amt), 6),
                "interest_inr": None,
                "dividend_inr": None,
                "capital_repayment_inr": None,
                "other_inr": None,
                "quarter": None,
                "record_date": None,
                "raw_disclosure_text": None,
                "source": "yfinance",
            }
        )
        accepted_dates.append(yf_dt)
        counts["yfinance"] += 1

    reconciled.sort(key=lambda r: r["ex_date"])
    return reconciled, counts


# ---------------------------------------------------------------------------
# Non-Destructive SQLite Upsert Persistence
# ---------------------------------------------------------------------------
def _upsert_distributions_safe(
    conn: sqlite3.Connection,
    trust_id: str,
    incoming_dists: List[Dict[str, Any]],
    dedup_window_days: int = DEDUP_WINDOW_DAYS,
) -> Dict[str, int]:
    """Non-destructive priority-preserving upsert for `distributions`.

    Guarantees:
    - NEVER wipes or drops existing rows.
    - NEVER overwrites an existing `source = 'nse_corp_actions'` row with a
      lower-priority `trust_profiles` or `yfinance` record within +/-10 days.
    - Only inserts new payouts outside +/-10d of equal/higher-priority rows,
      or upgrades an existing lower-priority row in place (1-for-1) when a
      strictly higher-priority source arrives.
    """
    existing_rows = conn.execute(
        """
        SELECT ex_date, source, quarter
        FROM distributions
        WHERE trust_id = ?
        """,
        (trust_id,),
    ).fetchall()

    # In-memory map of currently persisted rows: ex_date -> (date_obj, source, priority, quarter)
    persisted: Dict[str, Tuple[date, str, int, Optional[str]]] = {}
    for ex_str, src, qtr in existing_rows:
        persisted[str(ex_str)] = (
            datetime.strptime(str(ex_str), "%Y-%m-%d").date(),
            str(src),
            DIST_SOURCE_PRIORITY.get(str(src), 0),
            qtr,
        )

    upsert_sql = """
        INSERT OR REPLACE INTO distributions (
            trust_id, ex_date, amount_inr, interest_inr, dividend_inr,
            capital_repayment_inr, other_inr, quarter, record_date,
            raw_disclosure_text, source
        ) VALUES (
            :trust_id, :ex_date, :amount_inr, :interest_inr, :dividend_inr,
            :capital_repayment_inr, :other_inr, :quarter, :record_date,
            :raw_disclosure_text, :source
        )
    """

    for cand in sorted(
        incoming_dists,
        key=lambda r: (-DIST_SOURCE_PRIORITY.get(str(r["source"]), 0), r["ex_date"]),
    ):
        cand_ex = str(cand["ex_date"])
        cand_dt = datetime.strptime(cand_ex, "%Y-%m-%d").date()
        cand_src = str(cand["source"])
        cand_prio = DIST_SOURCE_PRIORITY.get(cand_src, 0)

        nearby = [
            (ex_k, info)
            for ex_k, info in persisted.items()
            if abs((cand_dt - info[0]).days) <= dedup_window_days
        ]

        if not nearby:
            conn.execute(upsert_sql, cand)
            persisted[cand_ex] = (cand_dt, cand_src, cand_prio, cand.get("quarter"))
            continue

        # Never touch or duplicate when any nearby existing row has higher priority
        if any(info[2] > cand_prio for _, info in nearby):
            continue

        # Exact date match with equal priority -> safe in-place refresh (preserve quarter if missing)
        if cand_ex in persisted and persisted[cand_ex][2] == cand_prio:
            row_payload = dict(cand)
            if not row_payload.get("quarter") and persisted[cand_ex][3]:
                row_payload["quarter"] = persisted[cand_ex][3]
            conn.execute(upsert_sql, row_payload)
            persisted[cand_ex] = (
                cand_dt,
                cand_src,
                cand_prio,
                row_payload.get("quarter"),
            )
            continue

        # Nearby row of equal priority on a slightly different date -> skip to avoid duplicates
        if any(info[2] == cand_prio for _, info in nearby):
            continue

        # All nearby rows have strictly LOWER priority -> upgrade the single closest row 1-for-1
        closest_ex, closest_info = min(
            nearby, key=lambda pair: abs((cand_dt - pair[1][0]).days)
        )
        row_payload = dict(cand)
        if not row_payload.get("quarter") and closest_info[3]:
            row_payload["quarter"] = closest_info[3]

        if closest_ex == cand_ex:
            conn.execute(upsert_sql, row_payload)
        else:
            # Update primary key row cleanly in 1-for-1 replacement (count never decreases)
            conn.execute(
                "DELETE FROM distributions WHERE trust_id = ? AND ex_date = ?",
                (trust_id, closest_ex),
            )
            conn.execute(upsert_sql, row_payload)
            persisted.pop(closest_ex, None)

        persisted[cand_ex] = (
            cand_dt,
            cand_src,
            cand_prio,
            row_payload.get("quarter"),
        )

    # Re-read authoritative source counts from SQLite
    counts = {"nse_corp_actions": 0, "trust_profiles": 0, "yfinance": 0}
    for src, cnt in conn.execute(
        "SELECT source, COUNT(*) FROM distributions WHERE trust_id = ? GROUP BY source",
        (trust_id,),
    ).fetchall():
        if src in counts:
            counts[src] = int(cnt)
    return counts


def persist_trust_bundle_incremental(
    conn: sqlite3.Connection,
    entry: TrustRegistryEntry,
    profile: Dict[str, Any],
    active_ticker: Optional[str],
    ticker_status: str,
    fetched_df: pd.DataFrame,
    reconciled_dists: List[Dict[str, Any]],
    updated_utc: str,
    prev_state: Dict[str, Any],
    fetch_succeeded: bool,
) -> TrustIngestionResult:
    """Non-destructively upsert trust metadata, daily prices, and distributions."""
    prev_price_count = int(prev_state.get("price_row_count") or 0)
    prev_latest_date = prev_state.get("latest_price_date")
    prev_latest_price = prev_state.get("latest_price_inr")
    prev_updated_utc = str(prev_state.get("last_updated_utc") or updated_utc)

    # Ensure parent trust row exists BEFORE upserting child rows (foreign key integrity)
    effective_updated_utc = updated_utc if fetch_succeeded else prev_updated_utc
    effective_ticker = active_ticker or prev_state.get("active_ticker")
    effective_status = (
        ticker_status
        if fetch_succeeded
        else str(prev_state.get("ticker_status") or ticker_status)
    )

    conn.execute(
        """
        INSERT INTO trusts (
            trust_id, name, short_name, nse_symbol, bse_code, category,
            sub_sector, sponsor, listing_date, published_nav_inr,
            nav_as_of_date, net_debt_to_gav_pct, credit_rating,
            operational_metric_label, operational_metric_value, wale_years,
            portfolio_summary, data_source_note, primary_ticker, active_ticker,
            ticker_status, price_row_count, earliest_price_date,
            latest_price_date, last_updated_utc
        ) VALUES (
            :trust_id, :name, :short_name, :nse_symbol, :bse_code, :category,
            :sub_sector, :sponsor, :listing_date, :published_nav_inr,
            :nav_as_of_date, :net_debt_to_gav_pct, :credit_rating,
            :operational_metric_label, :operational_metric_value, :wale_years,
            :portfolio_summary, :data_source_note, :primary_ticker,
            :active_ticker, :ticker_status, :price_row_count,
            :earliest_price_date, :latest_price_date, :last_updated_utc
        )
        ON CONFLICT(trust_id) DO UPDATE SET
            name = excluded.name,
            short_name = excluded.short_name,
            nse_symbol = excluded.nse_symbol,
            bse_code = excluded.bse_code,
            category = excluded.category,
            sub_sector = excluded.sub_sector,
            sponsor = excluded.sponsor,
            listing_date = excluded.listing_date,
            published_nav_inr = excluded.published_nav_inr,
            nav_as_of_date = excluded.nav_as_of_date,
            net_debt_to_gav_pct = excluded.net_debt_to_gav_pct,
            credit_rating = excluded.credit_rating,
            operational_metric_label = excluded.operational_metric_label,
            operational_metric_value = excluded.operational_metric_value,
            wale_years = excluded.wale_years,
            portfolio_summary = excluded.portfolio_summary,
            data_source_note = excluded.data_source_note,
            primary_ticker = excluded.primary_ticker,
            active_ticker = COALESCE(excluded.active_ticker, trusts.active_ticker),
            ticker_status = excluded.ticker_status,
            last_updated_utc = excluded.last_updated_utc
        """,
        {
            "trust_id": entry.trust_id,
            "name": profile["name"],
            "short_name": profile["short_name"],
            "nse_symbol": profile["nse_symbol"],
            "bse_code": profile["bse_code"],
            "category": profile["category"],
            "sub_sector": profile["sub_sector"],
            "sponsor": profile["sponsor"],
            "listing_date": profile["listing_date"],
            "published_nav_inr": profile["published_nav_inr"],
            "nav_as_of_date": profile["nav_as_of_date"],
            "net_debt_to_gav_pct": profile["net_debt_to_gav_pct"],
            "credit_rating": profile["credit_rating"],
            "operational_metric_label": profile["operational_metric_label"],
            "operational_metric_value": profile["operational_metric_value"],
            "wale_years": profile["wale_years"],
            "portfolio_summary": profile["portfolio_summary"],
            "data_source_note": profile["data_source_note"],
            "primary_ticker": entry.primary_ticker,
            "active_ticker": effective_ticker,
            "ticker_status": effective_status,
            "price_row_count": prev_price_count,
            "earliest_price_date": prev_state.get("earliest_price_date"),
            "latest_price_date": prev_latest_date,
            "last_updated_utc": effective_updated_utc,
        },
    )

    # Non-destructive upsert into daily_prices (NEVER delete existing rows)
    if not fetched_df.empty:
        price_rows = [
            (
                entry.trust_id,
                str(r["date"]),
                None if pd.isna(r["open"]) else float(r["open"]),
                None if pd.isna(r["high"]) else float(r["high"]),
                None if pd.isna(r["low"]) else float(r["low"]),
                float(r["close"]),
                None if pd.isna(r["adj_close"]) else float(r["adj_close"]),
                None if pd.isna(r["volume"]) else int(r["volume"]),
            )
            for _, r in fetched_df.iterrows()
        ]
        conn.executemany(
            """
            INSERT OR REPLACE INTO daily_prices (
                trust_id, date, open, high, low, close, adj_close, volume
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """,
            price_rows,
        )

    # Recompute authoritative price bounds & count directly from SQLite
    cnt_row = conn.execute(
        """
        SELECT COUNT(*), MIN(date), MAX(date)
        FROM daily_prices
        WHERE trust_id = ?
        """,
        (entry.trust_id,),
    ).fetchone()
    new_price_count = int(cnt_row[0]) if cnt_row else 0
    new_earliest = cnt_row[1] if cnt_row else None
    new_latest = cnt_row[2] if cnt_row else None

    latest_close_row = conn.execute(
        """
        SELECT close
        FROM daily_prices
        WHERE trust_id = ?
        ORDER BY date DESC
        LIMIT 1
        """,
        (entry.trust_id,),
    ).fetchone()
    new_latest_price = float(latest_close_row[0]) if latest_close_row else None

    conn.execute(
        """
        UPDATE trusts
        SET price_row_count = ?,
            earliest_price_date = ?,
            latest_price_date = ?
        WHERE trust_id = ?
        """,
        (new_price_count, new_earliest, new_latest, entry.trust_id),
    )

    # Non-destructive priority upsert into distributions
    dist_counts = _upsert_distributions_safe(
        conn=conn,
        trust_id=entry.trust_id,
        incoming_dists=reconciled_dists,
    )
    total_dists = sum(dist_counts.values())

    return TrustIngestionResult(
        trust_id=entry.trust_id,
        name=entry.name,
        short_name=entry.short_name,
        primary_ticker=entry.primary_ticker,
        active_ticker=effective_ticker,
        ticker_status=effective_status,
        history_df=fetched_df,
        yf_dividends=[],
        price_row_count=new_price_count,
        earliest_date=new_earliest,
        latest_date=new_latest,
        latest_price_inr=new_latest_price,
        prev_latest_date=prev_latest_date,
        prev_latest_price_inr=prev_latest_price,
        rows_added=new_price_count - prev_price_count,
        fetch_succeeded=fetch_succeeded,
        nse_dist_count=dist_counts["nse_corp_actions"],
        json_dist_count=dist_counts["trust_profiles"],
        yf_dist_count=dist_counts["yfinance"],
        total_dist_count=total_dists,
    )


def _snapshot_existing_db(
    conn: sqlite3.Connection,
) -> Tuple[int, int, int, Dict[str, Dict[str, Any]]]:
    """Snapshot pre-run row counts and per-trust state for guardrails & audit diffs."""
    prev_prices_total = int(
        conn.execute("SELECT COUNT(*) FROM daily_prices").fetchone()[0]
    )
    prev_dists_total = int(
        conn.execute("SELECT COUNT(*) FROM distributions").fetchone()[0]
    )
    prev_nse_dists_total = int(
        conn.execute(
            "SELECT COUNT(*) FROM distributions WHERE source = 'nse_corp_actions'"
        ).fetchone()[0]
    )

    per_trust: Dict[str, Dict[str, Any]] = {}
    rows = conn.execute(
        """
        SELECT t.trust_id, t.active_ticker, t.ticker_status, t.price_row_count,
               t.earliest_price_date, t.latest_price_date, t.last_updated_utc,
               (
                   SELECT dp.close
                   FROM daily_prices dp
                   WHERE dp.trust_id = t.trust_id
                   ORDER BY dp.date DESC
                   LIMIT 1
               ) AS latest_close
        FROM trusts t
        """
    ).fetchall()
    for r in rows:
        per_trust[str(r[0])] = {
            "active_ticker": r[1],
            "ticker_status": r[2],
            "price_row_count": int(r[3] or 0),
            "earliest_price_date": r[4],
            "latest_price_date": r[5],
            "last_updated_utc": r[6],
            "latest_price_inr": float(r[7]) if r[7] is not None else None,
        }
    return prev_prices_total, prev_dists_total, prev_nse_dists_total, per_trust


def fetch_data(
    mode: str = "daily",
    db_path: Path = DB_PATH,
    profiles_path: Path = PROFILES_PATH,
) -> List[TrustIngestionResult]:
    """Execute the safe incremental (`daily`) or `full` SQLite ingestion pipeline.

    Enforces pre-commit row-count guardrails so neither `daily_prices` nor
    `distributions` (nor `nse_corp_actions` rows) can ever decrease.
    """
    if mode not in {"daily", "full"}:
        raise ValueError(f"Unsupported mode {mode!r}; expected 'daily' or 'full'.")

    profiles = load_and_validate_profiles(profiles_path)
    universe = get_universe()

    today = date.today()
    full_start_dt = today - timedelta(days=LOOKBACK_YEARS * 365 + 7)
    updated_utc = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")

    logger.info("Starting fetch_data pipeline (mode=%s, today=%s)...", mode, today.isoformat())
    nse_session = create_nse_session(timeout=8.0)
    nse_blocked = False
    nse_corp_failures = 0

    db_path.parent.mkdir(parents=True, exist_ok=True)
    results: List[TrustIngestionResult] = []

    conn = sqlite3.connect(db_path)
    try:
        init_db(conn)
        (
            prev_prices_total,
            prev_dists_total,
            prev_nse_dists_total,
            prev_per_trust,
        ) = _snapshot_existing_db(conn)

        for idx, entry in enumerate(universe):
            prev_state = prev_per_trust.get(entry.trust_id, {})
            logger.info(
                "Processing %-10s (mode=%s, prev_latest=%s)...",
                entry.trust_id,
                mode,
                prev_state.get("latest_price_date") or "NONE",
            )

            # 1. Fetch daily prices
            if mode == "daily":
                (
                    resolved_ticker,
                    ticker_status,
                    fetched_df,
                    yf_divs,
                    nse_blocked,
                ) = _resolve_daily_prices(
                    entry=entry,
                    today=today,
                    nse_session=nse_session,
                    nse_blocked=nse_blocked,
                    prev_state=prev_state,
                )
            else:
                (
                    resolved_ticker,
                    ticker_status,
                    fetched_df,
                    yf_divs,
                    nse_blocked,
                ) = _resolve_full_prices(
                    entry=entry,
                    start_dt=full_start_dt,
                    end_dt=today,
                    nse_session=nse_session,
                    nse_blocked=nse_blocked,
                )

            fetch_succeeded = not fetched_df.empty

            # 2. Fetch official NSE Corporate Actions (graceful skip if cloud IP blocked)
            nse_dists: List[NSEDistributionRecord] = []
            if not nse_blocked:
                if idx > 0:
                    time.sleep(0.45)
                nse_dists = fetch_nse_distributions_for_symbol(
                    trust_id=entry.trust_id,
                    nse_symbol=entry.nse_symbol,
                    session=nse_session,
                    timeout=8.0,
                    max_retries=1 if mode == "daily" else 2,
                )
                if not nse_dists:
                    nse_corp_failures += 1
                    if mode == "daily" and nse_corp_failures >= 3:
                        nse_blocked = True
                        logger.warning(
                            "NSE Corporate Actions unreachable for 3 consecutive symbols; "
                            "skipping remaining NSE calls in daily mode and keeping existing DB records intact."
                        )
                else:
                    nse_corp_failures = 0

            # 3. Reconcile incoming candidates (existing NSE rows are protected in SQLite upsert)
            profile = profiles[entry.trust_id]
            reconciled, _ = reconcile_distributions_3tier(
                trust_id=entry.trust_id,
                nse_records=nse_dists,
                json_distributions=profile["quarterly_distributions"],
                yf_dividends=yf_divs,
            )

            # 4. Non-destructive upsert into SQLite
            res = persist_trust_bundle_incremental(
                conn=conn,
                entry=entry,
                profile=profile,
                active_ticker=resolved_ticker,
                ticker_status=ticker_status,
                fetched_df=fetched_df,
                reconciled_dists=reconciled,
                updated_utc=updated_utc,
                prev_state=prev_state,
                fetch_succeeded=fetch_succeeded,
            )
            results.append(res)

        # 5. Pre-commit Row-Count Safety Guardrails
        after_prices_total = int(
            conn.execute("SELECT COUNT(*) FROM daily_prices").fetchone()[0]
        )
        after_dists_total = int(
            conn.execute("SELECT COUNT(*) FROM distributions").fetchone()[0]
        )
        after_nse_dists_total = int(
            conn.execute(
                "SELECT COUNT(*) FROM distributions WHERE source = 'nse_corp_actions'"
            ).fetchone()[0]
        )

        if (
            after_prices_total < prev_prices_total
            or after_dists_total < prev_dists_total
            or after_nse_dists_total < prev_nse_dists_total
        ):
            conn.rollback()
            raise RuntimeError(
                "DATA INTEGRITY GUARDRAIL ABORT: Row counts decreased during update! "
                f"daily_prices: {prev_prices_total} -> {after_prices_total}, "
                f"distributions: {prev_dists_total} -> {after_dists_total}, "
                f"nse_corp_actions: {prev_nse_dists_total} -> {after_nse_dists_total}. "
                "Transaction rolled back."
            )

        conn.commit()
        logger.info(
            "Guardrail OK -> daily_prices: %d -> %d (+%d) | distributions: %d -> %d (+%d) | "
            "nse_corp_actions preserved: %d -> %d",
            prev_prices_total,
            after_prices_total,
            after_prices_total - prev_prices_total,
            prev_dists_total,
            after_dists_total,
            after_dists_total - prev_dists_total,
            prev_nse_dists_total,
            after_nse_dists_total,
        )
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()

    logger.info("SQLite ingestion complete (mode=%s) -> %s", mode, db_path)
    return results


def run_ingestion(
    db_path: Path = DB_PATH,
    profiles_path: Path = PROFILES_PATH,
    mode: str = "daily",
) -> List[TrustIngestionResult]:
    """Backward-compatible wrapper around `fetch_data`."""
    return fetch_data(mode=mode, db_path=db_path, profiles_path=profiles_path)


# ---------------------------------------------------------------------------
# Verification Reports (Incremental Delta Summary + Table A/B)
# ---------------------------------------------------------------------------
def print_daily_summary_table(
    results: List[TrustIngestionResult],
    db_path: Path = DB_PATH,
) -> None:
    """Print clean incremental update summary showing prev -> new dates, prices & deltas."""
    header = (
        f"{'Trust':<18} | {'Active Ticker':<19} | {'Prev Date':<10} | "
        f"{'New Date':<10} | {'New Close (₹)':>13} | {'Rows +':>6} | "
        f"{'Price Rows':>10} | {'NSE':>3} | {'Dists':>5}"
    )
    sep = "-" * len(header)
    print("\n" + "=" * len(header))
    print("INCREMENTAL PRICE & DISTRIBUTION UPDATE SUMMARY")
    print("=" * len(header))
    print(header)
    print(sep)

    total_added = 0
    total_nse = 0
    total_dists = 0
    total_prices = 0
    for res in results:
        total_added += res.rows_added
        total_nse += res.nse_dist_count
        total_dists += res.total_dist_count
        total_prices += res.price_row_count
        price_str = (
            f"₹{res.latest_price_inr:,.2f}" if res.latest_price_inr is not None else "N/A"
        )
        print(
            f"{res.short_name:<18} | {(res.active_ticker or 'NONE'):<19} | "
            f"{(res.prev_latest_date or 'N/A'):<10} | {(res.latest_date or 'N/A'):<10} | "
            f"{price_str:>13} | {res.rows_added:>+6d} | "
            f"{res.price_row_count:>10d} | {res.nse_dist_count:>3d} | {res.total_dist_count:>5d}"
        )

    print(sep)
    print(
        f"TOTALS: {len(results)} trusts | +{total_added} price rows added "
        f"(total {total_prices:,}) | NSE distributions preserved: {total_nse} / {total_dists} total"
    )
    print("=" * len(header))


def print_verification_tables(
    results: List[TrustIngestionResult],
    db_path: Path = DB_PATH,
) -> None:
    """Print Table A (ticker & 3-tier distribution audit) and Table B (NSE sample)."""
    header_a = (
        f"{'Trust':<20} | {'Resolved Ticker':<20} | {'Status':<8} | "
        f"{'Price Rows':>10} | {'Earliest':<10} | {'Latest':<10} | "
        f"{'NSE':>3} | {'JSON':>4} | {'YF':>3} | {'Total':>5}"
    )
    sep_a = "-" * len(header_a)
    print("\n" + "=" * len(header_a))
    print("TABLE A — TICKER RESOLUTION & 3-TIER DISTRIBUTION SOURCE BREAKDOWN")
    print("=" * len(header_a))
    print(header_a)
    print(sep_a)

    flagged: List[TrustIngestionResult] = []
    for res in results:
        print(
            f"{res.short_name:<20} | {(res.active_ticker or 'NONE'):<20} | "
            f"{res.ticker_status:<8} | {res.price_row_count:>10d} | "
            f"{(res.earliest_date or 'N/A'):<10} | {(res.latest_date or 'N/A'):<10} | "
            f"{res.nse_dist_count:>3d} | {res.json_dist_count:>4d} | "
            f"{res.yf_dist_count:>3d} | {res.total_dist_count:>5d}"
        )
        if res.ticker_status == "UNRESOLVED" or res.price_row_count < MIN_HEALTHY_TRADING_DAYS:
            flagged.append(res)

    print(sep_a)
    if flagged:
        print(
            f"[DATA QUALITY FLAGS] {len(flagged)} trust(s) with < {MIN_HEALTHY_TRADING_DAYS} rows:"
        )
        for item in flagged:
            print(
                f"  - {item.trust_id}: status={item.ticker_status}, "
                f"ticker={item.active_ticker}, rows={item.price_row_count}"
            )
    else:
        print(
            f"[OK] All {len(results)} trusts resolved with >= "
            f"{MIN_HEALTHY_TRADING_DAYS} trading days."
        )

    with sqlite3.connect(db_path) as conn:
        sample_df = pd.read_sql_query(
            """
            SELECT t.short_name, d.ex_date, d.amount_inr, d.interest_inr,
                   d.dividend_inr, d.capital_repayment_inr, d.other_inr, d.source
            FROM distributions d
            JOIN trusts t ON t.trust_id = d.trust_id
            WHERE d.source = 'nse_corp_actions'
            ORDER BY d.ex_date DESC, t.short_name ASC
            LIMIT 5
            """,
            conn,
        )

    header_b = (
        f"{'Trust':<20} | {'Ex-Date':<10} | {'Total DPU':>9} | "
        f"{'Interest':>8} | {'Dividend':>8} | {'Cap Repay':>9} | {'Source':<16}"
    )
    sep_b = "-" * len(header_b)
    print("\n" + "=" * len(header_b))
    print("TABLE B — SAMPLE OF LATEST 5 OFFICIAL NSE-PARSED DISTRIBUTIONS")
    print("=" * len(header_b))
    print(header_b)
    print(sep_b)

    if sample_df.empty:
        print("(No NSE Corporate Actions rows persisted; check NSE connectivity logs.)")
    else:
        for _, r in sample_df.iterrows():
            int_s = "—" if pd.isna(r["interest_inr"]) else f"{float(r['interest_inr']):.4f}"
            div_s = "—" if pd.isna(r["dividend_inr"]) else f"{float(r['dividend_inr']):.4f}"
            cap_s = (
                "—"
                if pd.isna(r["capital_repayment_inr"])
                else f"{float(r['capital_repayment_inr']):.4f}"
            )
            print(
                f"{str(r['short_name']):<20} | {str(r['ex_date']):<10} | "
                f"{float(r['amount_inr']):>9.4f} | {int_s:>8} | "
                f"{div_s:>8} | {cap_s:>9} | {str(r['source']):<16}"
            )
    print(sep_b)


def main(argv: Optional[List[str]] = None) -> None:
    """CLI entrypoint for `python -m src.fetch_data [--mode daily|full]`."""
    parser = argparse.ArgumentParser(
        description="Safe incremental/full SQLite ingestion for Listed Indian REITs & InvITs."
    )
    parser.add_argument(
        "--mode",
        choices=("daily", "full"),
        default="daily",
        help="Ingestion mode: 'daily' (default, 30-day non-destructive upsert) or 'full' (5Y backfill upsert).",
    )
    args = parser.parse_args(argv)

    try:
        results = fetch_data(mode=args.mode)
    except Exception as exc:
        logger.error("fetch_data failed: %s", exc)
        sys.exit(1)

    print_daily_summary_table(results)
    if args.mode == "full":
        print_verification_tables(results)


if __name__ == "__main__":
    main()
