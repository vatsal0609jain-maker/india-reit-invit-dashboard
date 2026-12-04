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


def build_personal_return_excel(
    calc_result: Dict[str, Any],
    trust_name: str,
    tax_config: Any,
) -> bytes:
    """Build a 2-sheet Personal Return & Live `=XIRR()` Audit `.xlsx` workbook.

    Sheet 1 (`Return_Summary`):
        Position inputs, Indian REIT/InvIT tax assumptions, Pre-Tax vs. Post-Tax
        reconciliation with live Excel `=XIRR(...)` formulas referencing Sheet 2,
        `0.00%` Python-vs-Excel variance checks, and Per-Tranche Breakdown table.
    Sheet 2 (`XIRR_Cash_Flows`):
        Exact chronological cash flow vector (`Date` as true Excel serial,
        `Event Type`, `Description`, `Pre-Tax Cash Flow (₹)`, `Post-Tax Cash Flow (₹)`,
        `Distribution Tax (₹)`, `Eligible Units`).
    """
    output = BytesIO()
    workbook = xlsxwriter.Workbook(
        output,
        {"in_memory": True, "nan_inf_to_errors": True},
    )
    fmts = _build_formats(workbook)

    title_fmt = workbook.add_format(
        {
            "font_name": "Calibri",
            "font_size": 14,
            "bold": True,
            "font_color": "#FFFFFF",
            "bg_color": "#0F172A",
            "valign": "vcenter",
            "indent": 1,
        }
    )
    sec_fmt = workbook.add_format(
        {
            "font_name": "Calibri",
            "font_size": 11,
            "bold": True,
            "font_color": "#0F172A",
            "bg_color": "#E2E8F0",
            "border": 1,
            "border_color": "#CBD5E1",
            "valign": "vcenter",
        }
    )
    lbl_fmt = workbook.add_format(
        {
            "font_name": "Calibri",
            "font_size": 11,
            "bold": True,
            "font_color": "#334155",
            "bg_color": "#F8FAFC",
            "border": 1,
            "border_color": "#CBD5E1",
            "valign": "vcenter",
        }
    )

    # Extract tax config attributes cleanly from dataclass or dict
    if isinstance(tax_config, dict):
        slab_pct = float(tax_config.get("slab_rate_pct", 30.0))
        inc_cess = bool(tax_config.get("include_cess", True))
        div_mode = str(tax_config.get("dividend_tax_mode", "Exempt (FY27 Rule)"))
        inc_exit_cg = bool(tax_config.get("include_exit_cg_tax", True))
        app_ltcg_ex = bool(tax_config.get("apply_ltcg_exemption", False))
    else:
        slab_pct = float(getattr(tax_config, "slab_rate_pct", 30.0))
        inc_cess = bool(getattr(tax_config, "include_cess", True))
        div_mode = str(getattr(tax_config, "dividend_tax_mode", "Exempt (FY27 Rule)"))
        inc_exit_cg = bool(getattr(tax_config, "include_exit_cg_tax", True))
        app_ltcg_ex = bool(getattr(tax_config, "apply_ltcg_exemption", False))

    xirr_df: pd.DataFrame = calc_result["xirr_schedule_df"]
    tranche_df: pd.DataFrame = calc_result["tranche_summary_df"]
    last_cf_excel_row = len(xirr_df) + 1  # Row 1 is header; data rows are 2..N

    # =========================================================================
    # SHEET 1 — Return_Summary
    # =========================================================================
    ws1 = workbook.add_worksheet("Return_Summary")
    ws1.freeze_panes(2, 0)
    ws1.set_row(0, 30)
    ws1.merge_range(
        0, 0, 0, 11,
        f"Personal Return & Multi-Tranche Post-Tax XIRR Audit — {trust_name}",
        title_fmt,
    )

    # Left Block (Cols A-B): Position & Tax Assumptions
    # Right Block (Cols D-F): Return & Live Excel XIRR Reconciliation
    ws1.set_row(2, 24)
    ws1.merge_range(2, 0, 2, 1, "Position & Tax Assumptions", sec_fmt)
    ws1.merge_range(2, 3, 2, 5, "Return & Live Excel =XIRR() Reconciliation", sec_fmt)

    assumptions_rows: List[Tuple[str, Any, str]] = [
        ("Trust", trust_name, "text"),
        ("Valuation Date", calc_result["latest_price_date"], "date"),
        ("Latest Close (₹)", calc_result["latest_price_inr"], "inr"),
        ("Total Units Held", calc_result["total_units"], "num2"),
        ("Weighted Avg Buy Price (₹)", calc_result["weighted_avg_buy_price"], "inr"),
        ("Total Invested (₹)", calc_result["total_invested_inr"], "inr"),
        ("Adjusted Cost Basis u/s 48 (₹)", calc_result["adjusted_cost_basis_inr"], "inr"),
        ("Marginal Tax Slab", slab_pct / 100.0, "pct"),
        ("4% Health & Edu Cess", "Included (1.04x)" if inc_cess else "Excluded", "text"),
        ("Dividend Tax Mode", div_mode, "text"),
        ("Exit Capital Gains Tax", "Included (MTM)" if inc_exit_cg else "Excluded", "text"),
        ("Sec 112A ₹1.25L Exemption", "Applied" if app_ltcg_ex else "Not Applied (Conservative)", "text"),
    ]

    for i, (lbl, val, kind) in enumerate(assumptions_rows):
        r = 3 + i
        ws1.set_row(r, 20)
        ws1.write_string(r, 0, lbl, lbl_fmt)
        if kind == "date":
            _write_optional_date(ws1, r, 1, val, fmts["date_even"])
        elif kind == "inr":
            _write_optional_number(ws1, r, 1, val, fmts["inr_even"])
        elif kind == "pct":
            _write_optional_number(ws1, r, 1, val, fmts["pct_even"])
        elif kind == "num2":
            _write_optional_number(ws1, r, 1, val, fmts["num2_even"])
        else:
            ws1.write_string(r, 1, str(val), fmts["text_even"])

    # Reconciliation Table Headers (Row 3, Cols D..F)
    ws1.write(3, 3, "Metric", fmts["header"])
    ws1.write(3, 4, "Pre-Tax", fmts["header"])
    ws1.write(3, 5, "Post-Tax", fmts["header"])

    pre_xirr_dec = _pct_decimal(calc_result["pre_tax_xirr_pct"])
    post_xirr_dec = _pct_decimal(calc_result["post_tax_xirr_pct"])
    has_xirr = len(xirr_df) >= 2 and pre_xirr_dec is not None and post_xirr_dec is not None

    recon_static: List[Tuple[str, Any, Any, str]] = [
        ("Current / Net Exit Value (₹)", calc_result["current_value_inr"], calc_result["current_value_inr"] - calc_result["exit_cg_tax_inr"], "inr"),
        ("Unrealized Price Gain (₹)", calc_result["unrealized_price_gain_inr"], calc_result["unrealized_price_gain_inr"], "inr"),
        ("Cash Distributions Earned (₹)", calc_result["gross_cash_flow_inr"], calc_result["net_cash_flow_inr"], "inr"),
        ("Distribution Tax Paid (₹)", 0.0, -calc_result["distribution_tax_inr"], "inr"),
        ("Hypothetical Exit CG Tax (₹)", 0.0, -calc_result["exit_cg_tax_inr"], "inr"),
        ("Total Rupee Return (₹)", calc_result["pre_tax_total_return_inr"], calc_result["post_tax_total_return_inr"], "inr"),
        ("Total Absolute Return (%)", _pct_decimal(calc_result["pre_tax_total_return_pct"]), _pct_decimal(calc_result["post_tax_total_return_pct"]), "pct_signed"),
        ("Effective Yield on Cost (%)", _pct_decimal(calc_result["effective_yield_on_cost_pct"]), _pct_decimal(calc_result["effective_yield_on_cost_pct"]), "pct"),
    ]

    for idx_r, (lbl, v_pre, v_post, kind) in enumerate(recon_static):
        r = 4 + idx_r
        sfx = "_even" if idx_r % 2 == 0 else "_odd"
        ws1.write_string(r, 3, lbl, lbl_fmt)
        fmt_key = f"{kind}{sfx}"
        _write_optional_number(ws1, r, 4, v_pre, fmts[fmt_key])
        _write_optional_number(ws1, r, 5, v_post, fmts[fmt_key])

    # Rows 12..14 (0-indexed): Python XIRR, Live Excel =XIRR(), and Variance Check
    r_py_xirr = 12   # Excel row 13
    r_xl_xirr = 13   # Excel row 14
    r_var_chk = 14   # Excel row 15

    ws1.write_string(r_py_xirr, 3, "Python Engine XIRR (%)", lbl_fmt)
    _write_optional_number(ws1, r_py_xirr, 4, pre_xirr_dec, fmts["pct_signed_even"])
    _write_optional_number(ws1, r_py_xirr, 5, post_xirr_dec, fmts["pct_signed_even"])

    ws1.write_string(r_xl_xirr, 3, "Excel Live =XIRR() (%)", fmts["header_formula"])
    if has_xirr:
        f_pre_xirr = f"=XIRR(XIRR_Cash_Flows!D2:D{last_cf_excel_row}, XIRR_Cash_Flows!A2:A{last_cf_excel_row})"
        f_post_xirr = f"=XIRR(XIRR_Cash_Flows!E2:E{last_cf_excel_row}, XIRR_Cash_Flows!A2:A{last_cf_excel_row})"
        ws1.write_formula(r_xl_xirr, 4, f_pre_xirr, fmts["pct_signed_odd"], pre_xirr_dec)
        ws1.write_formula(r_xl_xirr, 5, f_post_xirr, fmts["pct_signed_odd"], post_xirr_dec)
    else:
        ws1.write_string(r_xl_xirr, 4, "N/A (<15d)", fmts["center_odd"])
        ws1.write_string(r_xl_xirr, 5, "N/A (<15d)", fmts["center_odd"])

    ws1.write_string(r_var_chk, 3, "XIRR Variance Check (Excel − Python)", fmts["header_check"])
    if has_xirr:
        ws1.write_formula(r_var_chk, 4, f"=E{r_xl_xirr + 1}-E{r_py_xirr + 1}", fmts["check_even"], 0.0)
        ws1.write_formula(r_var_chk, 5, f"=F{r_xl_xirr + 1}-F{r_py_xirr + 1}", fmts["check_even"], 0.0)
    else:
        ws1.write_blank(r_var_chk, 4, None, fmts["check_even"])
        ws1.write_blank(r_var_chk, 5, None, fmts["check_even"])

    # Per-Tranche Breakdown Table starting at Row 17
    tr_title_row = 17
    tr_hdr_row = 18
    ws1.set_row(tr_title_row, 24)
    ws1.merge_range(tr_title_row, 0, tr_title_row, 11, "Per-Tranche Breakdown & Section 48 Adjusted Cost of Acquisition", sec_fmt)
    ws1.set_row(tr_hdr_row, 28)

    tr_headers = [
        "Tranche",
        "Purchase Date",
        "Units",
        "Buy Price (₹)",
        "Invested (₹)",
        "Cap Repay / Unit (₹)",
        "Adj CoA / Unit (₹)",
        "Holding Days",
        "Tax Bucket",
        "Taxable CG (₹)",
        "Current Value (₹)",
        "Net Tranche Gain (₹)",
    ]
    for c_idx, hdr in enumerate(tr_headers):
        ws1.write(tr_hdr_row, c_idx, hdr, fmts["header"])

    for idx_t, (_, tr) in enumerate(tranche_df.iterrows(), start=1):
        r = tr_hdr_row + idx_t
        sfx = "_even" if idx_t % 2 == 1 else "_odd"
        ws1.set_row(r, 20)
        ws1.write_number(r, 0, int(tr["tranche_num"]), fmts[f"rank{sfx}"])
        _write_optional_date(ws1, r, 1, tr["purchase_date"], fmts[f"date{sfx}"])
        _write_optional_number(ws1, r, 2, tr["units"], fmts[f"num2{sfx}"])
        _write_optional_number(ws1, r, 3, tr["purchase_price_inr"], fmts[f"inr{sfx}"])
        _write_optional_number(ws1, r, 4, tr["invested_inr"], fmts[f"inr{sfx}"])
        _write_optional_number(ws1, r, 5, tr["cap_repay_per_unit_inr"], fmts[f"inr{sfx}"])
        _write_optional_number(ws1, r, 6, tr["adjusted_coa_per_unit_inr"], fmts[f"inr{sfx}"])
        _write_optional_number(ws1, r, 7, tr["holding_days"], fmts[f"int{sfx}"])
        ws1.write_string(r, 8, str(tr["gain_type"]), fmts[f"center{sfx}"])
        _write_optional_number(ws1, r, 9, tr["taxable_gain_inr"], fmts[f"inr{sfx}"])
        _write_optional_number(ws1, r, 10, tr["current_value_inr"], fmts[f"inr{sfx}"])
        _write_optional_number(ws1, r, 11, tr["tranche_net_gain_inr"], fmts[f"inr{sfx}"])

    ws1_col_widths = [28, 24, 10, 32, 18, 18, 18, 14, 14, 18, 18, 20]
    for c_idx, width in enumerate(ws1_col_widths):
        ws1.set_column(c_idx, c_idx, width)

    # =========================================================================
    # SHEET 2 — XIRR_Cash_Flows (Exact Excel =XIRR() Range Backing)
    # =========================================================================
    ws2 = workbook.add_worksheet("XIRR_Cash_Flows")
    ws2.freeze_panes(1, 0)
    ws2.set_row(0, 28)

    cf_headers = [
        "Date",                      # A
        "Event Type",                # B
        "Description",               # C
        "Pre-Tax Cash Flow (₹)",     # D
        "Post-Tax Cash Flow (₹)",    # E
        "Distribution Tax (₹)",      # F
        "Eligible Units",            # G
    ]
    for c_idx, hdr in enumerate(cf_headers):
        ws2.write(0, c_idx, hdr, fmts["header"])

    cf_widths = [len(h) for h in cf_headers]
    for r_idx, row in enumerate(xirr_df.itertuples(index=False), start=1):
        sfx = "_even" if r_idx % 2 == 1 else "_odd"
        ws2.set_row(r_idx, 20)
        _write_optional_date(ws2, r_idx, 0, row.date, fmts[f"date{sfx}"])
        ws2.write_string(r_idx, 1, str(row.event_type), fmts[f"center{sfx}"])
        ws2.write_string(r_idx, 2, str(row.description), fmts[f"text{sfx}"])
        _write_optional_number(ws2, r_idx, 3, row.pre_tax_cf_inr, fmts[f"inr{sfx}"])
        _write_optional_number(ws2, r_idx, 4, row.post_tax_cf_inr, fmts[f"inr{sfx}"])
        _write_optional_number(ws2, r_idx, 5, row.dist_tax_inr, fmts[f"inr{sfx}"])
        _write_optional_number(ws2, r_idx, 6, row.eligible_units, fmts[f"num2{sfx}"])

        cf_widths[1] = max(cf_widths[1], len(str(row.event_type)))
        cf_widths[2] = max(cf_widths[2], len(str(row.description)))

    ws2.autofilter(0, 0, len(xirr_df), len(cf_headers) - 1)
    _autofit_columns(ws2, cf_headers, cf_widths, max_cap=56)

    workbook.close()
    output.seek(0)
    return output.getvalue()

