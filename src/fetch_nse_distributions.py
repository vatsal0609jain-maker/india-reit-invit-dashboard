"""Official NSE India Corporate Actions distribution fetcher & regex tax-split parser.

Fetches historical cash distributions directly from NSE India's Corporate Actions
endpoint (`https://www.nseindia.com/api/corporates-corporateActions?index=equities&symbol={NSE_SYMBOL}`),
parses Section 10(23FC) / 115UA tax-head components (Interest, Dividend,
Capital Repayment / SPV Debt Repayment, Other / Treasury Income), and preserves
the raw NSE disclosure text for auditability.

Designed for strict resilience: if NSE blocks, throttles, or times out (e.g.
from a cloud IP), every fetch fails gracefully with a warning log and returns
an empty list so `src/fetch_data.py` seamlessly falls back to
`trust_profiles.json` + `yfinance`.
"""

from __future__ import annotations

import logging
import re
import time
from dataclasses import dataclass
from datetime import datetime
from typing import Any, Dict, List, Optional, Tuple

import requests

logger = logging.getLogger("fetch_nse_distributions")

NSE_HOME_URL = "https://www.nseindia.com"
NSE_CORP_ACTIONS_URL = (
    "https://www.nseindia.com/api/corporates-corporateActions"
    "?index=equities&symbol={symbol}"
)

DEFAULT_HEADERS: Dict[str, str] = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/131.0.0.0 Safari/537.36"
    ),
    "Accept": "application/json, text/plain, */*",
    "Accept-Language": "en-US,en;q=0.9",
    "Referer": "https://www.nseindia.com/",
}

DISTRIBUTION_KEYWORDS = (
    "distribution",
    "dividend",
    "interest",
    "return of capital",
    "capital repayment",
    "repayment of spv",
    "repayment of debt",
    "repayment of capital",
)

CURRENCY_AMOUNT_RE = re.compile(
    r"(?:rs\.?|re\.?|inr|₹)\s*(\d+(?:\.\d+)?)",
    flags=re.IGNORECASE,
)

BREAKDOWN_INTRO_RE = re.compile(
    r"\b(?:consisting\s+of|consists\s+of|consist\s+of|comprising\s+of|comprising|comprises\s+of|comprises)\b",
    flags=re.IGNORECASE,
)

CLAUSE_SPLIT_RE = re.compile(
    r"\s*(?:[/&;,]|(?:\band\b(?=\s*(?:rs\.?|re\.?|inr|₹|\binterest\b|\bdividend\b|"
    r"\bexempt\b|\btaxable\b|\brepay|\breturn\b|\bcapital\b|\bamorti|\bother\b|\btreas|\btresur))))\s*",
    flags=re.IGNORECASE,
)


@dataclass
class NSEDistributionRecord:
    """Structured cash distribution parsed from an NSE Corporate Actions item."""

    trust_id: str
    nse_symbol: str
    ex_date: str
    record_date: Optional[str]
    total_dpu_inr: float
    interest_inr: Optional[float]
    dividend_inr: Optional[float]
    capital_repayment_inr: Optional[float]
    other_inr: Optional[float]
    raw_disclosure_text: str
    source: str = "nse_corp_actions"


def create_nse_session(timeout: float = 12.0) -> requests.Session:
    """Create a persistent `requests.Session` warmed up with NSE homepage cookies."""
    session = requests.Session()
    session.headers.update(DEFAULT_HEADERS)
    try:
        resp = session.get(NSE_HOME_URL, timeout=timeout)
        if resp.status_code != 200:
            logger.warning(
                "NSE homepage warmup returned HTTP %s; proceeding cautiously.",
                resp.status_code,
            )
        time.sleep(0.5)
    except requests.RequestException as exc:
        logger.warning("NSE homepage warmup failed (%s); NSE fetches may be skipped.", exc)
    return session


def _parse_nse_date(raw_date: Optional[str]) -> Optional[str]:
    """Convert NSE date strings (e.g. `30-Oct-2026` or `2026-10-30`) to ISO `YYYY-MM-DD`."""
    if not raw_date:
        return None
    cleaned = str(raw_date).strip()
    if not cleaned or cleaned in {"-", "--", "N/A", "NA"}:
        return None
    for fmt in ("%d-%b-%Y", "%d-%B-%Y", "%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"):
        try:
            return datetime.strptime(cleaned, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return None


def _classify_clause(clause_lower: str) -> Optional[str]:
    """Classify a single NSE distribution component clause into a tax head.

    Order matters: `other_inr` patterns (`interest on fd`, `fixed deposit`,
    `treasury`, `other income`) are evaluated BEFORE generic `interest` so
    REIT-level FD/treasury interest is never misclassified as SPV loan interest.
    """
    if any(
        tok in clause_lower
        for tok in (
            "other income",
            "treasury",
            "tresury",
            "interest on fd",
            "interest on fixed deposit",
            "fixed deposit",
            "surplus fund",
            "mutual fund",
            "bank deposit",
        )
    ):
        return "other_inr"

    if any(
        tok in clause_lower
        for tok in (
            "repay",  # covers repayment, repayemt (real NSE typo)
            "return of capital",
            "capital repayment",
            "capital reduction",
            "amorti",  # amortization / amortisation
            "redemption",
            "spv debt",
            "spv level debt",
            "spv loan",
        )
    ):
        return "capital_repayment_inr"

    if "dividend" in clause_lower:
        return "dividend_inr"

    if "interest" in clause_lower:
        return "interest_inr"

    return None


def parse_nse_purpose(
    purpose_text: str,
) -> Tuple[
    Optional[float],
    Optional[float],
    Optional[float],
    Optional[float],
    Optional[float],
]:
    """Parse total DPU and tax-head splits from an NSE corporate action `subject` string.

    Returns:
        `(total_dpu_inr, interest_inr, dividend_inr, capital_repayment_inr, other_inr)`
        When no component breakdown is disclosed in the string, the 4 component
        values are returned as `None` (preserving the exact total DPU).
        When a component breakdown is parsed, the components are reconciled to
        sum exactly to `total_dpu_inr`.
    """
    text = " ".join(str(purpose_text or "").split())
    if not text:
        return None, None, None, None, None

    intro_match = BREAKDOWN_INTRO_RE.search(text)
    header_part = text[: intro_match.start()] if intro_match else text
    breakdown_part = text[intro_match.end() :] if intro_match else ""

    # 1. Extract headline total DPU from the header (fallback to whole string)
    total_match = CURRENCY_AMOUNT_RE.search(header_part)
    total_dpu: Optional[float] = (
        round(float(total_match.group(1)), 6) if total_match else None
    )

    # 2. Parse component clauses if a breakdown exists (or if single-head dividend/interest)
    comp: Dict[str, float] = {
        "interest_inr": 0.0,
        "dividend_inr": 0.0,
        "capital_repayment_inr": 0.0,
        "other_inr": 0.0,
    }
    matched_any_component = False

    if breakdown_part:
        for raw_clause in CLAUSE_SPLIT_RE.split(breakdown_part):
            clause = raw_clause.strip()
            if not clause:
                continue
            amt_match = CURRENCY_AMOUNT_RE.search(clause)
            if not amt_match:
                continue
            amt = float(amt_match.group(1))
            bucket = _classify_clause(clause.lower())
            if bucket is None:
                bucket = "other_inr"
            comp[bucket] += amt
            matched_any_component = True
    else:
        # Handle simple single-head disclosures like "Dividend - Rs 2.50 Per Unit"
        if total_dpu is not None:
            bucket = _classify_clause(header_part.lower())
            if bucket is not None and "distribution" not in header_part.lower():
                comp[bucket] = total_dpu
                matched_any_component = True

    if not matched_any_component:
        if total_dpu is None:
            # Last resort: look for any Rs/Re amount in the entire string
            fallback_match = CURRENCY_AMOUNT_RE.search(text)
            if fallback_match:
                total_dpu = round(float(fallback_match.group(1)), 6)
        return total_dpu, None, None, None, None

    comp_sum = sum(comp.values())
    if total_dpu is None or total_dpu <= 0.0:
        total_dpu = round(comp_sum, 6)
    else:
        residual = round(total_dpu - comp_sum, 6)
        if residual > 1e-5:
            # Absorb positive residual (e.g. unlabelled treasury/other rounding) into other_inr
            comp["other_inr"] = round(comp["other_inr"] + residual, 6)
        elif residual < -1e-5:
            # Guard against minor rounding excess (<= 0.05) by trimming largest bucket;
            # if discrepancy is large, discard unverified split and keep total only.
            if abs(residual) <= 0.05:
                largest_key = max(comp, key=lambda k: comp[k])
                comp[largest_key] = max(0.0, round(comp[largest_key] + residual, 6))
            else:
                return round(total_dpu, 6), None, None, None, None

    return (
        round(total_dpu, 6),
        round(comp["interest_inr"], 6),
        round(comp["dividend_inr"], 6),
        round(comp["capital_repayment_inr"], 6),
        round(comp["other_inr"], 6),
    )


def _is_distribution_action(subject: str) -> bool:
    """Return True if the NSE corporate action represents a cash distribution."""
    lower = str(subject or "").lower()
    return any(kw in lower for kw in DISTRIBUTION_KEYWORDS)


def fetch_nse_distributions_for_symbol(
    trust_id: str,
    nse_symbol: str,
    session: Optional[requests.Session] = None,
    max_retries: int = 3,
    timeout: float = 12.0,
) -> List[NSEDistributionRecord]:
    """Fetch and parse official cash distributions for one NSE symbol.

    Fails gracefully on HTTP errors, blocks, or timeouts by logging a warning
    and returning an empty list.
    """
    sess = session or create_nse_session(timeout=timeout)
    url = NSE_CORP_ACTIONS_URL.format(symbol=nse_symbol)

    payload: Optional[List[Dict[str, Any]]] = None
    for attempt in range(1, max_retries + 1):
        try:
            resp = sess.get(url, timeout=timeout)
            if resp.status_code == 200:
                parsed_json = resp.json()
                if isinstance(parsed_json, list):
                    payload = parsed_json
                    break
                logger.warning(
                    "Unexpected NSE payload type for %s: %s",
                    nse_symbol,
                    type(parsed_json).__name__,
                )
                return []
            if resp.status_code in (401, 403, 429):
                backoff = 0.8 * attempt
                logger.warning(
                    "NSE returned HTTP %s for %s (attempt %d/%d); re-warming cookies after %.1fs.",
                    resp.status_code,
                    nse_symbol,
                    attempt,
                    max_retries,
                    backoff,
                )
                time.sleep(backoff)
                try:
                    sess.get(NSE_HOME_URL, timeout=timeout)
                except requests.RequestException:
                    pass
                continue
            logger.warning(
                "NSE Corporate Actions HTTP %s for %s; skipping.",
                resp.status_code,
                nse_symbol,
            )
            return []
        except (requests.RequestException, ValueError) as exc:
            backoff = 0.8 * attempt
            logger.warning(
                "NSE fetch error for %s (attempt %d/%d): %s",
                nse_symbol,
                attempt,
                max_retries,
                exc,
            )
            if attempt < max_retries:
                time.sleep(backoff)

    if not payload:
        return []

    records_by_exdate: Dict[str, NSEDistributionRecord] = {}
    for item in payload:
        subject = str(item.get("subject") or item.get("purpose") or "").strip()
        if not subject or not _is_distribution_action(subject):
            continue

        ex_date = _parse_nse_date(item.get("exDate"))
        if not ex_date:
            continue
        record_date = _parse_nse_date(item.get("recDate"))

        total_dpu, interest, dividend, cap_repay, other = parse_nse_purpose(subject)
        if total_dpu is None or total_dpu <= 0.0:
            logger.debug(
                "Skipping unparseable NSE distribution for %s (%s): %s",
                nse_symbol,
                ex_date,
                subject,
            )
            continue

        rec = NSEDistributionRecord(
            trust_id=trust_id,
            nse_symbol=nse_symbol,
            ex_date=ex_date,
            record_date=record_date,
            total_dpu_inr=total_dpu,
            interest_inr=interest,
            dividend_inr=dividend,
            capital_repayment_inr=cap_repay,
            other_inr=other,
            raw_disclosure_text=subject,
            source="nse_corp_actions",
        )
        # Keep the richer record if duplicate ex_date appears in NSE response
        existing = records_by_exdate.get(ex_date)
        if existing is None or (
            existing.interest_inr is None and rec.interest_inr is not None
        ):
            records_by_exdate[ex_date] = rec

    records = sorted(records_by_exdate.values(), key=lambda r: r.ex_date)
    return records


def fetch_all_nse_distributions(
    trust_symbol_pairs: List[Tuple[str, str]],
    polite_delay_sec: float = 0.6,
) -> Dict[str, List[NSEDistributionRecord]]:
    """Fetch official NSE distributions for all `(trust_id, nse_symbol)` pairs."""
    session = create_nse_session()
    results: Dict[str, List[NSEDistributionRecord]] = {}

    for idx, (trust_id, nse_symbol) in enumerate(trust_symbol_pairs):
        if idx > 0:
            time.sleep(polite_delay_sec)
        recs = fetch_nse_distributions_for_symbol(
            trust_id=trust_id,
            nse_symbol=nse_symbol,
            session=session,
        )
        results[trust_id] = recs
        logger.info(
            "NSE Corporate Actions %-10s (%-10s): %2d parsed distributions",
            trust_id,
            nse_symbol,
            len(recs),
        )

    return results
