"""Idempotent SQLite ingestion pipeline for Listed Indian REITs & InvITs.

Features:
- Validates `data/trust_profiles.json` schema and tax-split invariants.
- Evaluates ALL candidate Yahoo Finance tickers per trust (`auto_adjust=False`)
  and picks the deepest valid daily history (preferring `.NS` over `.BO` when
  row counts are within 10%).
- Falls back automatically to NSE India's historical equity API for thinly
  traded InvITs (e.g. `CAPINVIT`, `NHIT`) whenever `yfinance` returns < 20 rows.
- Fetches official NSE Corporate Actions cash distributions via
  `src/fetch_nse_distributions.py` and reconciles payouts with a strict 3-tier
  waterfall (+/-10-day ex-date deduplication):
    1. Official NSE Corporate Actions API (`nse_corp_actions`)
    2. Curated `trust_profiles.json` (`trust_profiles`)
    3. `yfinance` `.dividends` (`yfinance`)

Run via:
    python -m src.fetch_data
"""

from __future__ import annotations

import json
import logging
import sqlite3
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
DEDUP_WINDOW_DAYS = 10
MIN_YF_ROWS_BEFORE_NSE_FALLBACK = 20
MIN_HEALTHY_TRADING_DAYS = 60
NS_OVER_BO_ROW_TOLERANCE = 0.90  # Prefer .NS if >= 90% of max candidate row count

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
    """Audit summary of ticker resolution and 3-tier distribution reconciliation."""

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

    # Idempotent migration for databases created prior to adding audit columns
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
def _fetch_single_yf_ticker(
    symbol: str,
    start_str: str,
    end_str: str,
) -> Tuple[pd.DataFrame, List[Tuple[str, float]]]:
    """Fetch up to 5Y daily OHLCV (auto_adjust=False) and dividends for one symbol."""
    try:
        ticker = yf.Ticker(symbol)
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


def _fetch_nse_historical_prices(
    nse_symbol: str,
    nse_series: str,
    start_dt: date,
    end_dt: date,
    session: requests.Session,
    max_chunks: int = 24,
    polite_delay_sec: float = 0.45,
) -> pd.DataFrame:
    """Fallback fetcher pulling daily OHLCV directly from NSE historical equity API.

    NSE's `historicalOR/cm/equity` endpoint returns up to ~70 trading rows per
    request (most recent first). This helper paginates backwards cleanly from
    `end_dt` down to `start_dt` so thinly traded InvITs (`CAPINVIT`, `NHIT`)
    obtain complete multi-year NSE daily close history.
    """
    collected: Dict[str, Dict[str, Any]] = {}
    chunk_end = end_dt
    consecutive_empty = 0

    for chunk_idx in range(max_chunks):
        if chunk_end < start_dt or consecutive_empty >= 2:
            break
        if chunk_idx > 0:
            time.sleep(polite_delay_sec)

        # NSE historicalOR/cm/equity enforces a <= 1-year date span per request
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
                resp = session.get(url, timeout=12.0)
                if resp.status_code != 200:
                    continue
                if not resp.text.lstrip().startswith("{"):
                    continue
                payload = resp.json()
                data = payload.get("data", [])
                if isinstance(data, list) and data:
                    rows = data
                    break
            except (requests.RequestException, ValueError):
                continue

        if not rows:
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
            # Entire 360-day window returned without hitting NSE's 70-row page cap
            chunk_end = chunk_start - timedelta(days=1)
        else:
            chunk_end = earliest_in_chunk - timedelta(days=1)

    if not collected:
        return pd.DataFrame()

    df = pd.DataFrame(collected.values()).sort_values("date").reset_index(drop=True)
    return df


def resolve_trust_prices(
    entry: TrustRegistryEntry,
    start_dt: date,
    end_dt: date,
    nse_session: requests.Session,
) -> TrustIngestionResult:
    """Evaluate ALL candidate tickers and choose the deepest valid price history.

    Selection rules:
    1. Probe every symbol in `entry.candidate_tickers` on `yfinance` (never
       stopping early on thin 1-5 row results).
    2. Select the symbol with the highest valid trading-day count, preferring
       `.NS` over `.BO` whenever a `.NS` candidate achieves at least 90% of
       the maximum row count across all candidates.
    3. If the best `yfinance` candidate still has fewer than 20 rows, query
       NSE India's historical equity API (`historicalOR/cm/equity`) as a
       resilient fallback for thinly traded InvITs.
    """
    start_str = start_dt.isoformat()
    end_str = (end_dt + timedelta(days=2)).isoformat()

    candidates: List[Tuple[str, pd.DataFrame, List[Tuple[str, float]]]] = []
    for sym in entry.candidate_tickers:
        df, divs = _fetch_single_yf_ticker(sym, start_str, end_str)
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

        # Among comparable candidates (within 10% of max rows):
        # prefer .NS over .BO, then higher row count, then most recent date.
        best_sym, best_df, best_divs = max(
            comparable,
            key=lambda item: (
                1 if item[0].endswith(".NS") else 0,
                len(item[1]),
                str(item[1]["date"].iloc[-1]),
            ),
        )

    # Optional NSE historical equity API fallback for thinly traded trusts
    if len(best_df) < MIN_YF_ROWS_BEFORE_NSE_FALLBACK:
        logger.info(
            "  yfinance returned only %d row(s) for %s; querying NSE historical API (%s/%s)...",
            len(best_df),
            entry.trust_id,
            entry.nse_symbol,
            entry.nse_series,
        )
        nse_hist_df = _fetch_nse_historical_prices(
            nse_symbol=entry.nse_symbol,
            nse_series=entry.nse_series,
            start_dt=start_dt,
            end_dt=end_dt,
            session=nse_session,
        )
        if len(nse_hist_df) > len(best_df):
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
        return TrustIngestionResult(
            trust_id=entry.trust_id,
            name=entry.name,
            short_name=entry.short_name,
            primary_ticker=entry.primary_ticker,
            active_ticker=None,
            ticker_status="UNRESOLVED",
            history_df=pd.DataFrame(),
            yf_dividends=[],
            price_row_count=0,
            earliest_date=None,
            latest_date=None,
        )

    status = "ACTIVE" if best_sym == entry.primary_ticker else "FALLBACK"
    return TrustIngestionResult(
        trust_id=entry.trust_id,
        name=entry.name,
        short_name=entry.short_name,
        primary_ticker=entry.primary_ticker,
        active_ticker=best_sym,
        ticker_status=status,
        history_df=best_df,
        yf_dividends=best_divs,
        price_row_count=len(best_df),
        earliest_date=str(best_df["date"].iloc[0]),
        latest_date=str(best_df["date"].iloc[-1]),
    )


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
    """Reconcile distributions using strict 3-tier waterfall priority:

    1. Priority 1: Official NSE Corporate Actions API (`source = "nse_corp_actions"`).
    2. Priority 2: Curated `trust_profiles.json` (`source = "trust_profiles"`).
    3. Priority 3: `yfinance` `.dividends` (`source = "yfinance"`).

    Any lower-priority record whose `ex_date` falls within +/-10 calendar days
    of a higher-priority record is deduplicated. When an NSE record matches a
    curated JSON record within +/-10 days, we optionally borrow the human
    quarter label (e.g. `Q2 FY27`) while strictly preserving NSE amounts,
    tax splits, ex-date, record-date, and raw disclosure text.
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
        # Borrow quarter tag from matching JSON entry if within +/-10d (metadata only)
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
# Persistence & Orchestration
# ---------------------------------------------------------------------------
def persist_trust_bundle(
    conn: sqlite3.Connection,
    entry: TrustRegistryEntry,
    profile: Dict[str, Any],
    resolution: TrustIngestionResult,
    reconciled_dists: List[Dict[str, Any]],
    updated_utc: str,
) -> None:
    """Idempotently upsert one trust's metadata, daily prices, and distributions."""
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
            active_ticker = excluded.active_ticker,
            ticker_status = excluded.ticker_status,
            price_row_count = excluded.price_row_count,
            earliest_price_date = excluded.earliest_price_date,
            latest_price_date = excluded.latest_price_date,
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
            "active_ticker": resolution.active_ticker,
            "ticker_status": resolution.ticker_status,
            "price_row_count": resolution.price_row_count,
            "earliest_price_date": resolution.earliest_date,
            "latest_price_date": resolution.latest_date,
            "last_updated_utc": updated_utc,
        },
    )

    conn.execute("DELETE FROM daily_prices WHERE trust_id = ?", (entry.trust_id,))
    if not resolution.history_df.empty:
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
            for _, r in resolution.history_df.iterrows()
        ]
        conn.executemany(
            """
            INSERT INTO daily_prices (
                trust_id, date, open, high, low, close, adj_close, volume
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """,
            price_rows,
        )

    conn.execute("DELETE FROM distributions WHERE trust_id = ?", (entry.trust_id,))
    if reconciled_dists:
        conn.executemany(
            """
            INSERT INTO distributions (
                trust_id, ex_date, amount_inr, interest_inr, dividend_inr,
                capital_repayment_inr, other_inr, quarter, record_date,
                raw_disclosure_text, source
            ) VALUES (
                :trust_id, :ex_date, :amount_inr, :interest_inr, :dividend_inr,
                :capital_repayment_inr, :other_inr, :quarter, :record_date,
                :raw_disclosure_text, :source
            )
            """,
            reconciled_dists,
        )


def run_ingestion(
    db_path: Path = DB_PATH,
    profiles_path: Path = PROFILES_PATH,
) -> List[TrustIngestionResult]:
    """Execute the full idempotent ingestion pipeline and return audit summaries."""
    profiles = load_and_validate_profiles(profiles_path)
    universe = get_universe()

    today = date.today()
    start_dt = today - timedelta(days=LOOKBACK_YEARS * 365 + 7)
    updated_utc = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")

    nse_session = create_nse_session()

    db_path.parent.mkdir(parents=True, exist_ok=True)
    results: List[TrustIngestionResult] = []

    with sqlite3.connect(db_path) as conn:
        init_db(conn)
        for idx, entry in enumerate(universe):
            logger.info("Processing %-10s (%s)...", entry.trust_id, entry.primary_ticker)

            # 1. Resolve daily prices (all yfinance candidates + NSE historical fallback)
            resolution = resolve_trust_prices(
                entry=entry,
                start_dt=start_dt,
                end_dt=today,
                nse_session=nse_session,
            )

            # 2. Fetch official NSE Corporate Actions distributions (polite pacing)
            if idx > 0:
                time.sleep(0.55)
            nse_dists = fetch_nse_distributions_for_symbol(
                trust_id=entry.trust_id,
                nse_symbol=entry.nse_symbol,
                session=nse_session,
            )

            # 3. 3-tier waterfall reconciliation
            profile = profiles[entry.trust_id]
            reconciled, counts = reconcile_distributions_3tier(
                trust_id=entry.trust_id,
                nse_records=nse_dists,
                json_distributions=profile["quarterly_distributions"],
                yf_dividends=resolution.yf_dividends,
            )
            resolution.nse_dist_count = counts["nse_corp_actions"]
            resolution.json_dist_count = counts["trust_profiles"]
            resolution.yf_dist_count = counts["yfinance"]
            resolution.total_dist_count = len(reconciled)

            persist_trust_bundle(
                conn=conn,
                entry=entry,
                profile=profile,
                resolution=resolution,
                reconciled_dists=reconciled,
                updated_utc=updated_utc,
            )
            results.append(resolution)
        conn.commit()

    logger.info("SQLite ingestion complete -> %s", db_path)
    return results


# ---------------------------------------------------------------------------
# Verification Reports (Table A & Table B)
# ---------------------------------------------------------------------------
def print_verification_tables(
    results: List[TrustIngestionResult],
    db_path: Path = DB_PATH,
) -> None:
    """Print Table A (ticker & 3-tier distribution audit) and Table B (NSE sample)."""
    # Table A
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

    # Table B: Latest 5 NSE-parsed distributions from SQLite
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


def main() -> None:
    """CLI entrypoint for `python -m src.fetch_data`."""
    results = run_ingestion()
    print_verification_tables(results)


if __name__ == "__main__":
    main()
