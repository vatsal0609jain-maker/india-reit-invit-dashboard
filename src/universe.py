"""Master registry of listed Indian REITs and InvITs for NSE/BSE ingestion.

Contains all 6 publicly listed Indian REITs and 7 major publicly listed InvITs
(13 trusts total) with primary NSE `.NS` symbols, NSE series codes (`RR`/`IV`),
and ordered fallback tickers for resilient `yfinance` and NSE API resolution.
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Dict, List, Literal, Tuple

Category = Literal["REIT", "InvIT"]


@dataclass(frozen=True)
class TrustRegistryEntry:
    """Immutable master registry record for a listed Indian REIT or InvIT."""

    trust_id: str
    name: str
    short_name: str
    category: Category
    sub_sector: str
    nse_symbol: str
    nse_series: str
    bse_code: str
    primary_ticker: str
    fallback_tickers: Tuple[str, ...]

    @property
    def candidate_tickers(self) -> List[str]:
        """Return primary ticker followed by ordered fallback symbols."""
        return [self.primary_ticker, *self.fallback_tickers]


MASTER_UNIVERSE: Tuple[TrustRegistryEntry, ...] = (
    # ------------------------------------------------------------------
    # Listed Indian REITs (6)
    # ------------------------------------------------------------------
    TrustRegistryEntry(
        trust_id="EMBASSY",
        name="Embassy Office Parks REIT",
        short_name="Embassy REIT",
        category="REIT",
        sub_sector="Commercial Office",
        nse_symbol="EMBASSY",
        nse_series="RR",
        bse_code="542602",
        primary_ticker="EMBASSY.NS",
        fallback_tickers=("EMBASSY.BO", "EMBASSY-RR.NS", "542602.BO"),
    ),
    TrustRegistryEntry(
        trust_id="MINDSPACE",
        name="Mindspace Business Parks REIT",
        short_name="Mindspace REIT",
        category="REIT",
        sub_sector="Commercial Office",
        nse_symbol="MINDSPACE",
        nse_series="RR",
        bse_code="543217",
        primary_ticker="MINDSPACE.NS",
        fallback_tickers=("MINDSPACE.BO", "MINDSPACE-RR.NS", "543217.BO"),
    ),
    TrustRegistryEntry(
        trust_id="BIRET",
        name="Brookfield India Real Estate Trust",
        short_name="Brookfield REIT",
        category="REIT",
        sub_sector="Commercial Office",
        nse_symbol="BIRET",
        nse_series="RR",
        bse_code="543261",
        primary_ticker="BIRET.NS",
        fallback_tickers=("BIRET.BO", "BIRET-RR.NS", "543261.BO"),
    ),
    TrustRegistryEntry(
        trust_id="NXST",
        name="Nexus Select Trust",
        short_name="Nexus Select",
        category="REIT",
        sub_sector="Retail Malls",
        nse_symbol="NXST",
        nse_series="RR",
        bse_code="543913",
        primary_ticker="NXST.NS",
        fallback_tickers=("NXST.BO", "NXST-RR.NS", "543913.BO"),
    ),
    TrustRegistryEntry(
        trust_id="KRT",
        name="Knowledge Realty Trust",
        short_name="Knowledge Realty",
        category="REIT",
        sub_sector="Commercial Office",
        nse_symbol="KRT",
        nse_series="RR",
        bse_code="544481",
        primary_ticker="KRT.NS",
        fallback_tickers=("KRT.BO", "544481.BO"),
    ),
    TrustRegistryEntry(
        trust_id="BAGMANE",
        name="Bagmane Prime Office REIT",
        short_name="Bagmane REIT",
        category="REIT",
        sub_sector="Commercial Office",
        nse_symbol="BAGMANE",
        nse_series="RR",
        bse_code="544758",
        primary_ticker="BAGMANE.NS",
        fallback_tickers=("BAGMANE.BO", "544758.BO"),
    ),
    # ------------------------------------------------------------------
    # Major Listed Indian InvITs (7)
    # ------------------------------------------------------------------
    TrustRegistryEntry(
        trust_id="INDIGRID",
        name="India Grid Trust (IndiGrid)",
        short_name="IndiGrid",
        category="InvIT",
        sub_sector="Power Transmission & Solar",
        nse_symbol="INDIGRID",
        nse_series="IV",
        bse_code="540565",
        primary_ticker="INDIGRID.NS",
        fallback_tickers=("INDIGRID.BO", "INDIGRID-IV.NS", "540565.BO"),
    ),
    TrustRegistryEntry(
        trust_id="PGINVIT",
        name="POWERGRID Infrastructure Investment Trust",
        short_name="PGInvIT",
        category="InvIT",
        sub_sector="Power Transmission",
        nse_symbol="PGINVIT",
        nse_series="IV",
        bse_code="543290",
        primary_ticker="PGINVIT.NS",
        fallback_tickers=("PGINVIT.BO", "PGINVIT-IV.NS", "543290.BO"),
    ),
    TrustRegistryEntry(
        trust_id="IRBINVIT",
        name="IRB InvIT Fund",
        short_name="IRB InvIT",
        category="InvIT",
        sub_sector="Roads & Highways",
        nse_symbol="IRBINVIT",
        nse_series="IV",
        bse_code="540526",
        primary_ticker="IRBINVIT.NS",
        fallback_tickers=("IRBINVIT.BO", "IRBINVIT-IV.NS", "540526.BO"),
    ),
    TrustRegistryEntry(
        trust_id="CUBEINVIT",
        name="Cube Highways Trust",
        short_name="Cube Highways",
        category="InvIT",
        sub_sector="Roads & Highways",
        nse_symbol="CUBEINVIT",
        nse_series="IV",
        bse_code="543899",
        primary_ticker="CUBEINVIT.NS",
        fallback_tickers=("CUBEINVIT.BO", "543899.BO", "CUBEINVIT-IV.NS"),
    ),
    TrustRegistryEntry(
        trust_id="CAPINVIT",
        name="Capital Infra Trust",
        short_name="Capital Infra",
        category="InvIT",
        sub_sector="Roads & Highways",
        nse_symbol="CAPINVIT",
        nse_series="IV",
        bse_code="544338",
        primary_ticker="CAPINVIT.NS",
        fallback_tickers=("CAPINVIT-IV.NS", "544338.BO", "CAPINVIT.BO"),
    ),
    TrustRegistryEntry(
        trust_id="NHIT",
        name="National Highways Infra Trust",
        short_name="NHIT",
        category="InvIT",
        sub_sector="Roads & Highways",
        nse_symbol="NHIT",
        nse_series="IV",
        bse_code="543385",
        primary_ticker="NHIT.NS",
        fallback_tickers=("NHIT-IV.NS", "543385.BO", "NHIT.BO"),
    ),
    TrustRegistryEntry(
        trust_id="INDUSINVIT",
        name="Indus Infra Trust",
        short_name="Indus Infra",
        category="InvIT",
        sub_sector="Roads & Highways",
        nse_symbol="INDUSINVIT",
        nse_series="IV",
        bse_code="544137",
        primary_ticker="INDUSINVIT.NS",
        fallback_tickers=("INDUSINVIT.BO", "544137.BO", "BHINVIT.NS"),
    ),
)


def get_universe() -> List[TrustRegistryEntry]:
    """Return the full ordered list of 13 listed Indian REITs and InvITs."""
    return list(MASTER_UNIVERSE)


def get_universe_map() -> Dict[str, TrustRegistryEntry]:
    """Return a dictionary mapping `trust_id` to its `TrustRegistryEntry`."""
    return {entry.trust_id: entry for entry in MASTER_UNIVERSE}
