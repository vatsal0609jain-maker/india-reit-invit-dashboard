"""4-Sheet Auditable Excel Workbook Export Engine (`xlsxwriter`).

Generates an institutional, in-memory `.xlsx` workbook reading exclusively from
the verified SQLite database (`data/reit_invit.db`) and `src/compute_metrics.py`:

1. `Summary_Metrics`           — Ranked executive summary table across all 13 trusts.
2. `Calculation_Audit`         — Raw inputs paired with live Excel formulas
                                 (`SUMIFS`, exact day-count CAGR, NAV P/D) and
                                 `0.00%` Python-vs-Excel variance checks.
3. `Historical_Daily_Prices`   — Full daily OHLCV + Distribution-Adjusted TRI panel.
4. `Historical_Distributions`  — Complete reconciled payout ledger with true Excel
                                 date serials and verbatim NSE disclosure text.
"""

from __future__ import annotations

from datetime import datetime
from io import BytesIO
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import numpy as np
import pandas as pd
import xlsxwriter

from src.compute_metrics import (
    DB_PATH,
    RISK_FREE_RATE,
    compute_all_metrics,
    load_database_tables,
)


def _to_datetime(date_str: Any) -> Optional[datetime]:
    """Parse an ISO YYYY-MM-DD string into a naive `datetime` for Excel serial dates."""
    if date_str is None or (isinstance(date_str, float) and np.isnan(date_str)):
        return None
    text = str(date_str).strip()
    if not text or text.lower() in {"none", "nan", "nat"}:
        return None
    try:
        return datetime.strptime(text[:10], "%Y-%m-%d")
    except ValueError:
        return None


def _is_valid_num(val: Any) -> bool:
    """Return True if `val` is a finite numeric value."""
    if val is None:
        return False
    try:
        fval = float(val)
        return not (np.isnan(fval) or np.isinf(fval))
    except (TypeError, ValueError):
        return False


def _pct_decimal(val: Any) -> Optional[float]:
    """Convert a percentage value (e.g. `12.87`) to Excel decimal (`0.1287`)."""
    return float(val) / 100.0 if _is_valid_num(val) else None


def _build_formats(workbook: xlsxwriter.Workbook) -> Dict[str, Any]:
    """Create institutional Calibri 11 cell formats with navy headers and zebra stripes."""
    base = {
        "font_name": "Calibri",
        "font_size": 11,
        "border": 1,
        "border_color": "#CBD5E1",
        "valign": "vcenter",
    }

    formats: Dict[str, Any] = {
        "header": workbook.add_format(
            {
                "font_name": "Calibri",
                "font_size": 11,
                "bold": True,
                "font_color": "#FFFFFF",
                "bg_color": "#0F172A",
                "border": 1,
                "border_color": "#1E293B",
                "align": "center",
                "valign": "vcenter",
                "text_wrap": True,
            }
        ),
        "header_formula": workbook.add_format(
            {
                "font_name": "Calibri",
                "font_size": 11,
                "bold": True,
                "font_color": "#FFFFFF",
                "bg_color": "#1E3A8A",
                "border": 1,
                "border_color": "#1E293B",
                "align": "center",
                "valign": "vcenter",
                "text_wrap": True,
            }
        ),
        "header_check": workbook.add_format(
            {
                "font_name": "Calibri",
                "font_size": 11,
                "bold": True,
                "font_color": "#FFFFFF",
                "bg_color": "#065F46",
                "border": 1,
                "border_color": "#064E3B",
                "align": "center",
                "valign": "vcenter",
                "text_wrap": True,
            }
        ),
    }

    for suffix, bg in (("_even", "#FFFFFF"), ("_odd", "#F8FAFC")):
        formats[f"text{suffix}"] = workbook.add_format({**base, "bg_color": bg, "align": "left"})
        formats[f"center{suffix}"] = workbook.add_format({**base, "bg_color": bg, "align": "center"})
        formats[f"int{suffix}"] = workbook.add_format(
            {**base, "bg_color": bg, "align": "right", "num_format": "#,##0"}
        )
        formats[f"rank{suffix}"] = workbook.add_format(
            {**base, "bg_color": bg, "align": "center", "bold": True, "num_format": "0"}
        )
        formats[f"inr{suffix}"] = workbook.add_format(
            {**base, "bg_color": bg, "align": "right", "num_format": "₹#,##0.00"}
        )
        formats[f"inr4{suffix}"] = workbook.add_format(
            {**base, "bg_color": bg, "align": "right", "num_format": "₹#,##0.0000"}
        )
        formats[f"num2{suffix}"] = workbook.add_format(
            {**base, "bg_color": bg, "align": "right", "num_format": "#,##0.00"}
        )
        formats[f"num1{suffix}"] = workbook.add_format(
            {**base, "bg_color": bg, "align": "right", "num_format": "#,##0.0"}
        )
        formats[f"pct{suffix}"] = workbook.add_format(
            {**base, "bg_color": bg, "align": "right", "num_format": "0.00%"}
        )
        formats[f"pct_signed{suffix}"] = workbook.add_format(
            {**base, "bg_color": bg, "align": "right", "num_format": "+0.00%;-0.00%;0.00%"}
        )
        formats[f"date{suffix}"] = workbook.add_format(
            {**base, "bg_color": bg, "align": "center", "num_format": "yyyy-mm-dd"}
        )
        formats[f"check{suffix}"] = workbook.add_format(
            {
                **base,
                "bg_color": "#ECFDF5" if suffix == "_even" else "#E6F9F0",
                "font_color": "#065F46",
                "bold": True,
                "align": "right",
                "num_format": "0.00%",
            }
        )

    return formats


def _write_optional_number(
    ws: Any, row: int, col: int, val: Any, fmt: Any
) -> None:
    """Write a numeric cell or true Excel blank if NaN/None."""
    if _is_valid_num(val):
        ws.write_number(row, col, float(val), fmt)
    else:
        ws.write_blank(row, col, None, fmt)


def _write_optional_date(
    ws: Any, row: int, col: int, date_str: Any, fmt: Any
) -> None:
    """Write a true Excel date serial or blank if missing."""
    dt = _to_datetime(date_str)
    if dt is not None:
        ws.write_datetime(row, col, dt, fmt)
    else:
        ws.write_blank(row, col, None, fmt)


def _autofit_columns(
    ws: Any, headers: List[str], col_max_lens: List[int], max_cap: int = 48
) -> None:
    """Set readable column widths with padding across headers and content."""
    for idx, (hdr, max_len) in enumerate(zip(headers, col_max_lens)):
        width = min(max(len(hdr) + 4, max_len + 3, 10), max_cap)
        ws.set_column(idx, idx, width)


def generate_audit_excel(
    db_path: Path = DB_PATH,
    risk_free_rate: float = RISK_FREE_RATE,
    metrics_df: Optional[pd.DataFrame] = None,
    tri_panel_df: Optional[pd.DataFrame] = None,
    trusts_df: Optional[pd.DataFrame] = None,
    prices_df: Optional[pd.DataFrame] = None,
    dists_df: Optional[pd.DataFrame] = None,
) -> Tuple[BytesIO, Dict[str, int]]:
    """Build the 4-sheet institutional Excel workbook in memory.

    Returns:
        `(excel_buffer, sheet_row_counts)` where `sheet_row_counts` maps each
        sheet name to its number of data rows (excluding the header row).
    """
    if trusts_df is None or prices_df is None or dists_df is None:
        trusts_df, prices_df, dists_df = load_database_tables(db_path)

    if metrics_df is None or tri_panel_df is None:
        metrics_df, tri_panel_df = compute_all_metrics(
            db_path=db_path, risk_free_rate=risk_free_rate
        )

    output = BytesIO()
    workbook = xlsxwriter.Workbook(
        output,
        {"in_memory": True, "nan_inf_to_errors": True},
    )
    fmts = _build_formats(workbook)
    row_counts: Dict[str, int] = {}

    # =========================================================================
    # SHEET 1 — Summary_Metrics
    # =========================================================================
    ws1 = workbook.add_worksheet("Summary_Metrics")
    ws1.freeze_panes(1, 0)
    ws1.set_row(0, 30)

    s1_headers = [
        "Rank",
        "Trust",
        "Category",
        "Sub-Sector",
        "Price (₹)",
        "TTM DPU (₹)",
        "TTM Yield",
        "TTM/Ann Yield",
        "1M Price Ret",
        "3M Price Ret",
        "6M Price Ret",
        "1Y Price Ret",
        "1Y Cash Dist Ret",
        "1Y Total Ret",
        "3Y TR CAGR",
        "Published NAV (₹)",
        "Prem/Disc to NAV",
        "Net Debt / GAV",
        "Occ (%) / Life (Yrs)",
        "WALE (Yrs)",
        "Volatility (1Y)",
        "Sharpe (1Y)",
        "Max DD (1Y)",
        "Composite Score",
    ]
    for c_idx, hdr in enumerate(s1_headers):
        ws1.write(0, c_idx, hdr, fmts["header"])

    s1_widths = [len(h) for h in s1_headers]
    for r_idx, (_, r) in enumerate(metrics_df.iterrows(), start=1):
        sfx = "_even" if r_idx % 2 == 1 else "_odd"
        ws1.set_row(r_idx, 20)

        ws1.write_number(r_idx, 0, int(r["rank"]), fmts[f"rank{sfx}"])
        ws1.write_string(r_idx, 1, str(r["short_name"]), fmts[f"text{sfx}"])
        ws1.write_string(r_idx, 2, str(r["category"]), fmts[f"center{sfx}"])
        ws1.write_string(r_idx, 3, str(r["sub_sector"]), fmts[f"text{sfx}"])
        _write_optional_number(ws1, r_idx, 4, r["latest_price_inr"], fmts[f"inr{sfx}"])
        _write_optional_number(ws1, r_idx, 5, r["ttm_dpu_inr"], fmts[f"inr{sfx}"])
        _write_optional_number(ws1, r_idx, 6, _pct_decimal(r["ttm_yield_pct"]), fmts[f"pct{sfx}"])
        _write_optional_number(ws1, r_idx, 7, _pct_decimal(r["annualized_yield_pct"]), fmts[f"pct{sfx}"])
        _write_optional_number(ws1, r_idx, 8, _pct_decimal(r["price_ret_1m_pct"]), fmts[f"pct_signed{sfx}"])
        _write_optional_number(ws1, r_idx, 9, _pct_decimal(r["price_ret_3m_pct"]), fmts[f"pct_signed{sfx}"])
        _write_optional_number(ws1, r_idx, 10, _pct_decimal(r["price_ret_6m_pct"]), fmts[f"pct_signed{sfx}"])
        _write_optional_number(ws1, r_idx, 11, _pct_decimal(r["price_return_1y_pct"]), fmts[f"pct_signed{sfx}"])
        _write_optional_number(ws1, r_idx, 12, _pct_decimal(r["cash_dist_return_1y_pct"]), fmts[f"pct_signed{sfx}"])
        _write_optional_number(ws1, r_idx, 13, _pct_decimal(r["tr_1y_cagr_pct"]), fmts[f"pct_signed{sfx}"])
        _write_optional_number(ws1, r_idx, 14, _pct_decimal(r["tr_3y_cagr_pct"]), fmts[f"pct_signed{sfx}"])
        _write_optional_number(ws1, r_idx, 15, r["published_nav_inr"], fmts[f"inr{sfx}"])
        _write_optional_number(ws1, r_idx, 16, _pct_decimal(r["nav_premium_discount_pct"]), fmts[f"pct_signed{sfx}"])
        _write_optional_number(ws1, r_idx, 17, _pct_decimal(r["net_debt_to_gav_pct"]), fmts[f"pct{sfx}"])
        _write_optional_number(ws1, r_idx, 18, r["operational_metric_value"], fmts[f"num1{sfx}"])
        _write_optional_number(ws1, r_idx, 19, r["wale_years"], fmts[f"num1{sfx}"])
        _write_optional_number(ws1, r_idx, 20, _pct_decimal(r["annualized_volatility_pct"]), fmts[f"pct{sfx}"])
        _write_optional_number(ws1, r_idx, 21, r["sharpe_ratio"], fmts[f"num2{sfx}"])
        _write_optional_number(ws1, r_idx, 22, _pct_decimal(r["max_drawdown_1y_pct"]), fmts[f"pct_signed{sfx}"])
        _write_optional_number(ws1, r_idx, 23, r["composite_score"], fmts[f"num1{sfx}"])

        s1_widths[1] = max(s1_widths[1], len(str(r["short_name"])))
        s1_widths[3] = max(s1_widths[3], len(str(r["sub_sector"])))

    ws1.autofilter(0, 0, len(metrics_df), len(s1_headers) - 1)
    _autofit_columns(ws1, s1_headers, s1_widths, max_cap=30)
    row_counts["Summary_Metrics"] = len(metrics_df)

    # =========================================================================
    # SHEET 2 — Calculation_Audit (LIVE EXCEL FORMULAS)
    # =========================================================================
    ws2 = workbook.add_worksheet("Calculation_Audit")
    ws2.freeze_panes(1, 0)
    ws2.set_row(0, 32)

    s2_headers = [
        "Trust ID",                 # A
        "Latest Price (₹)",         # B
        "Price Date",               # C
        "Published NAV (₹)",        # D
        "Start Price 1Y (₹)",       # E
        "TRI Start 1Y",             # F
        "TRI End",                  # G
        "Days 1Y",                  # H
        "TRI Start 3Y",             # I
        "Days 3Y",                  # J
        "Python TTM Yield",         # K
        "Python 1Y TR",             # L
        "Excel TTM DPU (₹)",        # M (Formula)
        "Excel TTM Yield",          # N (Formula)
        "Excel NAV Prem/Disc",      # O (Formula)
        "Excel 1Y Price Return",    # P (Formula)
        "Excel 1Y Cash Dist Ret",   # Q (Formula)
        "Excel 1Y Total Return",    # R (Formula)
        "Excel 3Y TR CAGR",         # S (Formula)
        "Yield Variance Check",     # T (Check)
        "1Y TR Variance Check",     # U (Check)
    ]
    for c_idx, hdr in enumerate(s2_headers):
        if c_idx >= 19:
            h_fmt = fmts["header_check"]
        elif c_idx >= 12:
            h_fmt = fmts["header_formula"]
        else:
            h_fmt = fmts["header"]
        ws2.write(0, c_idx, hdr, h_fmt)

    s2_widths = [len(h) for h in s2_headers]
    for idx, (_, r) in enumerate(metrics_df.iterrows(), start=1):
        excel_row = idx + 1  # 1-indexed Excel row number (header = row 1, data starts row 2)
        sfx = "_even" if idx % 2 == 1 else "_odd"
        ws2.set_row(idx, 20)

        # Raw auditable inputs (Cols A..L)
        ws2.write_string(idx, 0, str(r["trust_id"]), fmts[f"center{sfx}"])
        _write_optional_number(ws2, idx, 1, r["latest_price_inr"], fmts[f"inr{sfx}"])
        _write_optional_date(ws2, idx, 2, r["price_date"], fmts[f"date{sfx}"])
        _write_optional_number(ws2, idx, 3, r["published_nav_inr"], fmts[f"inr{sfx}"])
        _write_optional_number(ws2, idx, 4, r["start_price_1y"], fmts[f"inr{sfx}"])
        _write_optional_number(ws2, idx, 5, r["tri_start_1y"], fmts[f"num2{sfx}"])
        _write_optional_number(ws2, idx, 6, r["tri_end"], fmts[f"num2{sfx}"])
        _write_optional_number(ws2, idx, 7, r["days_1y"], fmts[f"int{sfx}"])
        _write_optional_number(ws2, idx, 8, r["tri_start_3y"], fmts[f"num2{sfx}"])
        _write_optional_number(ws2, idx, 9, r["days_3y"], fmts[f"int{sfx}"])
        _write_optional_number(ws2, idx, 10, _pct_decimal(r["ttm_yield_pct"]), fmts[f"pct{sfx}"])
        _write_optional_number(ws2, idx, 11, _pct_decimal(r["tr_1y_cagr_pct"]), fmts[f"pct_signed{sfx}"])

        # Live Excel formulas (Cols M..U) with pre-evaluated cached values
        f_ttm_dpu = (
            f'=SUMIFS(Historical_Distributions!$D:$D, Historical_Distributions!$A:$A, A{excel_row}, '
            f'Historical_Distributions!$B:$B, ">"&(C{excel_row}-365), '
            f'Historical_Distributions!$B:$B, "<="&C{excel_row})'
        )
        f_ttm_yld = f'=IF(AND(ISNUMBER(B{excel_row}),B{excel_row}>0), M{excel_row}/B{excel_row}, "")'
        f_nav_pd = f'=IF(AND(ISNUMBER(D{excel_row}),D{excel_row}>0), (B{excel_row}-D{excel_row})/D{excel_row}, "")'
        f_p1y = f'=IF(AND(ISNUMBER(E{excel_row}),E{excel_row}>0), (B{excel_row}-E{excel_row})/E{excel_row}, "")'
        f_c1y = f'=IF(AND(ISNUMBER(E{excel_row}),E{excel_row}>0), M{excel_row}/E{excel_row}, "")'
        f_tr1y = (
            f'=IF(AND(ISNUMBER(F{excel_row}),F{excel_row}>0,ISNUMBER(H{excel_row}),H{excel_row}>0), '
            f'(G{excel_row}/F{excel_row})^(365.25/H{excel_row})-1, "")'
        )
        f_tr3y = (
            f'=IF(AND(ISNUMBER(I{excel_row}),I{excel_row}>0,ISNUMBER(J{excel_row}),J{excel_row}>0), '
            f'(G{excel_row}/I{excel_row})^(365.25/J{excel_row})-1, "")'
        )
        f_yld_var = f'=IF(AND(ISNUMBER(N{excel_row}),ISNUMBER(K{excel_row})), N{excel_row}-K{excel_row}, "")'
        f_tr_var = f'=IF(AND(ISNUMBER(R{excel_row}),ISNUMBER(L{excel_row})), R{excel_row}-L{excel_row}, "")'

        cached_ttm_dpu = float(r["ttm_dpu_inr"]) if _is_valid_num(r["ttm_dpu_inr"]) else 0.0
        cached_ttm_yld = _pct_decimal(r["ttm_yield_pct"])
        cached_nav_pd = _pct_decimal(r["nav_premium_discount_pct"])
        cached_p1y = _pct_decimal(r["price_return_1y_pct"])
        cached_c1y = _pct_decimal(r["cash_dist_return_1y_pct"])
        cached_tr1y = _pct_decimal(r["tr_1y_cagr_pct"])
        cached_tr3y = _pct_decimal(r["tr_3y_cagr_pct"])

        ws2.write_formula(idx, 12, f_ttm_dpu, fmts[f"inr{sfx}"], cached_ttm_dpu)
        ws2.write_formula(idx, 13, f_ttm_yld, fmts[f"pct{sfx}"], cached_ttm_yld if cached_ttm_yld is not None else "")
        ws2.write_formula(idx, 14, f_nav_pd, fmts[f"pct_signed{sfx}"], cached_nav_pd if cached_nav_pd is not None else "")
        ws2.write_formula(idx, 15, f_p1y, fmts[f"pct_signed{sfx}"], cached_p1y if cached_p1y is not None else "")
        ws2.write_formula(idx, 16, f_c1y, fmts[f"pct_signed{sfx}"], cached_c1y if cached_c1y is not None else "")
        ws2.write_formula(idx, 17, f_tr1y, fmts[f"pct_signed{sfx}"], cached_tr1y if cached_tr1y is not None else "")
        ws2.write_formula(idx, 18, f_tr3y, fmts[f"pct_signed{sfx}"], cached_tr3y if cached_tr3y is not None else "")
        ws2.write_formula(idx, 19, f_yld_var, fmts[f"check{sfx}"], 0.0 if cached_ttm_yld is not None else "")
        ws2.write_formula(idx, 20, f_tr_var, fmts[f"check{sfx}"], 0.0 if cached_tr1y is not None else "")

        s2_widths[0] = max(s2_widths[0], len(str(r["trust_id"])))

    ws2.autofilter(0, 0, len(metrics_df), len(s2_headers) - 1)
    _autofit_columns(ws2, s2_headers, s2_widths, max_cap=26)
    row_counts["Calculation_Audit"] = len(metrics_df)

    # =========================================================================
    # SHEET 3 — Historical_Daily_Prices
    # =========================================================================
    ws3 = workbook.add_worksheet("Historical_Daily_Prices")
    ws3.freeze_panes(1, 0)
    ws3.set_row(0, 28)

    s3_headers = [
        "trust_id",
        "short_name",
        "date",
        "open",
        "high",
        "low",
        "close",
        "adj_close",
        "volume",
        "tri_index",
    ]
    for c_idx, hdr in enumerate(s3_headers):
        ws3.write(0, c_idx, hdr, fmts["header"])

    short_name_map = dict(zip(trusts_df["trust_id"], trusts_df["short_name"]))
    merged_prices = prices_df.merge(
        tri_panel_df[["trust_id", "date", "tri"]],
        on=["trust_id", "date"],
        how="left",
    ).sort_values(["trust_id", "date"]).reset_index(drop=True)

    s3_widths = [len(h) for h in s3_headers]
    for r_idx, row in enumerate(merged_prices.itertuples(index=False), start=1):
        sfx = "_even" if r_idx % 2 == 1 else "_odd"
        sname = str(short_name_map.get(row.trust_id, row.trust_id))

        ws3.write_string(r_idx, 0, str(row.trust_id), fmts[f"center{sfx}"])
        ws3.write_string(r_idx, 1, sname, fmts[f"text{sfx}"])
        _write_optional_date(ws3, r_idx, 2, row.date, fmts[f"date{sfx}"])
        _write_optional_number(ws3, r_idx, 3, row.open, fmts[f"inr{sfx}"])
        _write_optional_number(ws3, r_idx, 4, row.high, fmts[f"inr{sfx}"])
        _write_optional_number(ws3, r_idx, 5, row.low, fmts[f"inr{sfx}"])
        _write_optional_number(ws3, r_idx, 6, row.close, fmts[f"inr{sfx}"])
        _write_optional_number(ws3, r_idx, 7, row.adj_close, fmts[f"inr{sfx}"])
        _write_optional_number(ws3, r_idx, 8, row.volume, fmts[f"int{sfx}"])
        _write_optional_number(ws3, r_idx, 9, row.tri, fmts[f"num2{sfx}"])

        s3_widths[0] = max(s3_widths[0], len(str(row.trust_id)))
        s3_widths[1] = max(s3_widths[1], len(sname))

    ws3.autofilter(0, 0, len(merged_prices), len(s3_headers) - 1)
    _autofit_columns(ws3, s3_headers, s3_widths, max_cap=24)
    row_counts["Historical_Daily_Prices"] = len(merged_prices)

    # =========================================================================
    # SHEET 4 — Historical_Distributions
    # =========================================================================
    ws4 = workbook.add_worksheet("Historical_Distributions")
    ws4.freeze_panes(1, 0)
    ws4.set_row(0, 28)

    s4_headers = [
        "trust_id",                # A
        "ex_date",                 # B (True Excel date serial)
        "record_date",             # C
        "amount_inr",              # D (SUMIFS target)
        "interest_inr",            # E
        "dividend_inr",            # F
        "capital_repayment_inr",   # G
        "other_inr",               # H
        "source",                  # I
        "raw_disclosure_text",     # J
    ]
    for c_idx, hdr in enumerate(s4_headers):
        ws4.write(0, c_idx, hdr, fmts["header"])

    sorted_dists = dists_df.sort_values(
        ["trust_id", "ex_date"], ascending=[True, False]
    ).reset_index(drop=True)

    s4_widths = [len(h) for h in s4_headers]
    for r_idx, row in enumerate(sorted_dists.itertuples(index=False), start=1):
        sfx = "_even" if r_idx % 2 == 1 else "_odd"
        raw_txt = "" if pd.isna(row.raw_disclosure_text) else str(row.raw_disclosure_text)

        ws4.write_string(r_idx, 0, str(row.trust_id), fmts[f"center{sfx}"])
        _write_optional_date(ws4, r_idx, 1, row.ex_date, fmts[f"date{sfx}"])
        _write_optional_date(ws4, r_idx, 2, row.record_date, fmts[f"date{sfx}"])
        _write_optional_number(ws4, r_idx, 3, row.amount_inr, fmts[f"inr4{sfx}"])
        _write_optional_number(ws4, r_idx, 4, row.interest_inr, fmts[f"inr4{sfx}"])
        _write_optional_number(ws4, r_idx, 5, row.dividend_inr, fmts[f"inr4{sfx}"])
        _write_optional_number(ws4, r_idx, 6, row.capital_repayment_inr, fmts[f"inr4{sfx}"])
        _write_optional_number(ws4, r_idx, 7, row.other_inr, fmts[f"inr4{sfx}"])
        ws4.write_string(r_idx, 8, str(row.source), fmts[f"center{sfx}"])
        ws4.write_string(r_idx, 9, raw_txt, fmts[f"text{sfx}"])

        s4_widths[0] = max(s4_widths[0], len(str(row.trust_id)))
        s4_widths[8] = max(s4_widths[8], len(str(row.source)))
        s4_widths[9] = max(s4_widths[9], min(len(raw_txt), 75))

    ws4.autofilter(0, 0, len(sorted_dists), len(s4_headers) - 1)
    _autofit_columns(ws4, s4_headers, s4_widths, max_cap=78)
    row_counts["Historical_Distributions"] = len(sorted_dists)

    workbook.close()
    output.seek(0)
    return output, row_counts


def export_audit_excel_bytes(db_path: Path = DB_PATH) -> bytes:
    """Convenience helper returning raw `.xlsx` bytes for Streamlit download buttons."""
    buf, _ = generate_audit_excel(db_path=db_path)
    return buf.getvalue()
