"""
Exporters Module
Writes neatly organized CSV tables, per-month Excel workbooks,
and a consolidated multi-tab executive Excel workbook.
"""

import os
import csv
import logging
from typing import Any, Dict, List, Sequence, Tuple
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

logger = logging.getLogger("jb_extract.exporters")

DATASET_NAMES = [
    "executive_summary_asset_class",
    "executive_summary_net_receipts",
    "executive_summary_breakup_portfolio",
    "executive_summary_aum_by_account",
    "holdings_main",
    "transactions_main",
    "bank_transactions_main",
    "realised_gain_loss_main",
    "pms_executive_summary",
    "holdings_pms",
    "transactions_pms",
    "bank_transactions_pms",
    "realised_gain_loss_pms",
]

# Styling palette
NAVY_FILL = PatternFill("solid", fgColor="1B365D")
SUBHEADER_FILL = PatternFill("solid", fgColor="2C5282")
ZEBRA_FILL = PatternFill("solid", fgColor="F4F7FB")
TOTAL_FILL = PatternFill("solid", fgColor="E2E8F0")
PASS_FILL = PatternFill("solid", fgColor="DCFCE7")
WARN_FILL = PatternFill("solid", fgColor="FEF3C7")

TITLE_FONT = Font(name="Calibri", size=14, bold=True, color="1B365D")
SUBTITLE_FONT = Font(name="Calibri", size=10, italic=True, color="4A5568")
HEADER_FONT = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
BODY_FONT = Font(name="Calibri", size=10, color="1A202C")
BOLD_FONT = Font(name="Calibri", size=10, bold=True, color="1A202C")
POS_FONT = Font(name="Calibri", size=10, color="166534")
NEG_FONT = Font(name="Calibri", size=10, color="991B1B")

THIN_BORDER = Border(
    left=Side(style="thin", color="CBD5E1"),
    right=Side(style="thin", color="CBD5E1"),
    top=Side(style="thin", color="CBD5E1"),
    bottom=Side(style="thin", color="CBD5E1"),
)

CURRENCY_COLS = {
    "Holding Cost", "Market Value", "Dividend/Int", "Dividend/Interest", "Absolute G/L",
    "FYTD", "Month Amount", "Net Corpus 3 Year", "Net Corpus 1 Year", "Net Corpus FYTD",
    "Equity", "Fixed Income", "Cash & Cash", "Alternate Investments", "Total",
    "Amount", "Clean Price", "Stamp Duty", "STT/Expense", "TDS", "STT+Stamp Duty+TDS",
    "Deposit Amount", "Withdrawals Amount", "Balance Amount",
    "Total Purchase Amount", "Total Sell Amount", "Long Term Gain/Loss", "Short Term Gain/Loss",
    "Opening Market Value", "Capital In/Out", "Realized Gain", "Unrealized Gain",
    "Gain Prior to Take-over", "Income", "Fees And Expenses", "Accrued Income",
    "Closing Market Value", "Main Portfolio Cost", "Main Portfolio Value", "Main Unrealized G/L",
    "Monthly Net Receipts", "FYTD Net Receipts", "PMS Opening MV", "PMS Closing MV",
    "PMS Realized Gain", "PMS Unrealized Gain", "PMS Fees & Expenses",
}

RATE_OR_QTY_COLS = {
    "Quantity", "Total Holding", "Avg. Price/NAV", "Price/NAV", "Rate",
    "Avg. Purchase Rate", "Avg. Sell Rate",
}

PCT_COLS = {
    "Portfolio %", "Allocation %", "Alloc %", "XIRR 3 Year %", "XIRR 1 Year %", "XIRR FYTD %",
    "Absolute G/L %", "XIRR (SI) %", "SI Returns %", "Absolute %",
    "Portfolio Return %", "Benchmark Return %", "PMS Return %", "BSE 500 TRI %",
    "Equity %", "Fixed Income %", "Cash %", "Alt Inv %", "Main XIRR FYTD %", "Main XIRR 1Y %", "Main XIRR 3Y %",
}


def export_all_csvs(parsed_statements: List[Dict[str, Any]], csv_dir: str) -> Dict[str, str]:
    """Write consolidated CSV files (one per dataset) into csv_dir."""
    os.makedirs(csv_dir, exist_ok=True)
    written: Dict[str, str] = {}

    for ds in DATASET_NAMES:
        rows: List[Dict[str, Any]] = []
        for st in parsed_statements:
            rows.extend(st.get(ds, []))

        out_path = os.path.join(csv_dir, f"{ds}.csv")
        if rows:
            fieldnames = list(rows[0].keys())
            with open(out_path, "w", newline="", encoding="utf-8-sig") as f:
                writer = csv.DictWriter(f, fieldnames=fieldnames)
                writer.writeheader()
                for r in rows:
                    writer.writerow({k: ("" if r.get(k) is None else r.get(k)) for k in fieldnames})
        else:
            with open(out_path, "w", newline="", encoding="utf-8-sig") as f:
                f.write("")
        written[ds] = out_path

    return written


def _format_cell_value(cell, col_name: str, val: Any, is_total_row: bool = False) -> None:
    cell.value = val
    cell.font = BOLD_FONT if is_total_row else BODY_FONT
    cell.border = THIN_BORDER
    if isinstance(val, (int, float)):
        if col_name in CURRENCY_COLS:
            cell.number_format = "#,##0.00;(#,##0.00);\"-\""
            cell.alignment = Alignment(horizontal="right", vertical="center")
        elif col_name in RATE_OR_QTY_COLS:
            cell.number_format = "#,##0.0000;(#,##0.0000);\"-\""
            cell.alignment = Alignment(horizontal="right", vertical="center")
        elif col_name in PCT_COLS:
            cell.number_format = "0.00;(-0.00);\"-\""
            cell.alignment = Alignment(horizontal="right", vertical="center")
        else:
            cell.number_format = "#,##0"
            cell.alignment = Alignment(horizontal="right", vertical="center")
        if any(k in col_name for k in ("G/L", "Gain", "Return", "XIRR")):
            if val > 0:
                cell.font = POS_FONT
            elif val < 0:
                cell.font = NEG_FONT
    else:
        cell.alignment = Alignment(horizontal="left", vertical="center")


def _write_table_sheet(
    wb: openpyxl.Workbook,
    sheet_title: str,
    banner_title: str,
    banner_subtitle: str,
    rows: List[Dict[str, Any]],
    total_match_keys: Sequence[str] = ("Portfolio", "Grand Total", "Total"),
) -> None:
    ws = wb.create_sheet(title=sheet_title[:31])
    ws.views.sheetView[0].showGridLines = True

    ws["A1"] = banner_title
    ws["A1"].font = TITLE_FONT
    ws["A2"] = banner_subtitle
    ws["A2"].font = SUBTITLE_FONT

    if not rows:
        ws["A4"] = "No records for this section."
        ws["A4"].font = SUBTITLE_FONT
        return

    headers = list(rows[0].keys())
    header_row = 4
    for col_idx, h in enumerate(headers, start=1):
        c = ws.cell(row=header_row, column=col_idx, value=h)
        c.font = HEADER_FONT
        c.fill = NAVY_FILL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = THIN_BORDER
    ws.row_dimensions[header_row].height = 24

    for r_offset, rec in enumerate(rows, start=1):
        r_idx = header_row + r_offset
        is_tot = any(str(rec.get(k, "")).strip() in total_match_keys for k in headers[:4])
        for c_idx, h in enumerate(headers, start=1):
            c = ws.cell(row=r_idx, column=c_idx)
            _format_cell_value(c, h, rec.get(h), is_total_row=is_tot)
            if is_tot:
                c.fill = TOTAL_FILL
            elif r_offset % 2 == 0:
                c.fill = ZEBRA_FILL

    ws.freeze_panes = f"A{header_row + 1}"
    last_col_letter = get_column_letter(len(headers))
    ws.auto_filter.ref = f"A{header_row}:{last_col_letter}{header_row + len(rows)}"

    # Auto-fit column widths
    for c_idx, h in enumerate(headers, start=1):
        max_len = len(str(h))
        for rec in rows[:500]:
            v = rec.get(h)
            if v is not None:
                s = f"{v:,.2f}" if isinstance(v, float) else str(v)
                if len(s) > max_len:
                    max_len = len(s)
        ws.column_dimensions[get_column_letter(c_idx)].width = min(max(max_len + 4, 11), 52)


def _build_monthly_trend_rows(parsed_statements: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """Build month-by-month KPI matrix combining Main Portfolio and PMS summaries."""
    trend: List[Dict[str, Any]] = []
    for st in parsed_statements:
        meta = st["meta"]
        ac_list = st.get("executive_summary_asset_class", [])
        by_ac = {r["Asset Class"]: r for r in ac_list}
        port = by_ac.get("Portfolio", {})
        eq = by_ac.get("Equity", {})
        fi = by_ac.get("Fixed Income", {})
        ca = by_ac.get("Cash & Cash Equivalents", {})
        alt = by_ac.get("Alternative Investments", {})

        nr_list = st.get("executive_summary_net_receipts", [])
        nr_tot = next((r for r in nr_list if r["Category"] == "Total"), {})

        pms_es = st.get("pms_executive_summary", [])
        pms = pms_es[0] if pms_es else {}

        cost = port.get("Holding Cost")
        mv = port.get("Market Value")
        ugl = (mv - cost) if (mv is not None and cost is not None) else None

        trend.append({
            "Statement Month": meta.get("statement_month"),
            "As On Date": meta.get("as_on_date"),
            "Main Portfolio Cost": cost,
            "Main Portfolio Value": mv,
            "Main Unrealized G/L": ugl,
            "Main XIRR FYTD %": port.get("XIRR FYTD %"),
            "Main XIRR 1Y %": port.get("XIRR 1 Year %"),
            "Main XIRR 3Y %": port.get("XIRR 3 Year %"),
            "Equity %": eq.get("Portfolio %"),
            "Fixed Income %": fi.get("Portfolio %"),
            "Cash %": ca.get("Portfolio %"),
            "Alt Inv %": alt.get("Portfolio %"),
            "Monthly Net Receipts": nr_tot.get("Month Amount"),
            "FYTD Net Receipts": nr_tot.get("FYTD"),
            "PMS Opening MV": pms.get("Opening Market Value"),
            "PMS Closing MV": pms.get("Closing Market Value"),
            "PMS Realized Gain": pms.get("Realized Gain"),
            "PMS Unrealized Gain": pms.get("Unrealized Gain"),
            "PMS Fees & Expenses": pms.get("Fees And Expenses"),
            "PMS Return %": pms.get("Portfolio Return %"),
            "BSE 500 TRI %": pms.get("Benchmark Return %"),
        })
    return trend


def export_consolidated_excel(parsed_statements: List[Dict[str, Any]], output_xlsx: str) -> str:
    """Create the consolidated multi-tab Excel workbook across all statement months."""
    os.makedirs(os.path.dirname(output_xlsx), exist_ok=True)
    wb = openpyxl.Workbook()
    # Remove default sheet after creating custom ones
    default_ws = wb.active

    period_span = (
        f"{parsed_statements[0]['meta']['statement_month']} to {parsed_statements[-1]['meta']['statement_month']}"
        if parsed_statements
        else ""
    )

    # 1. Overview & Monthly Trend
    trend_rows = _build_monthly_trend_rows(parsed_statements)
    _write_table_sheet(
        wb,
        "Overview & Monthly Trend",
        "Julius Baer Portfolio — Monthly Trend & Performance Summary",
        f"Client: Hema Sridharan | Coverage: {period_span} ({len(parsed_statements)} statements)",
        trend_rows,
        total_match_keys=(),
    )

    # 2..14 Normalized datasets
    sheet_specs: List[Tuple[str, str, str]] = [
        ("executive_summary_asset_class", "Exec - Asset Class", "Executive Summary — Asset Class Allocation, XIRR & Net Corpus"),
        ("executive_summary_net_receipts", "Exec - Net Receipts", "Executive Summary — Net Receipts (Dividends & Interest)"),
        ("executive_summary_breakup_portfolio", "Exec - Portfolio Breakup", "Executive Summary — Breakup of Portfolio by Category"),
        ("executive_summary_aum_by_account", "Exec - AUM by Account", "Executive Summary — Breakup of AUM by Account"),
        ("holdings_main", "Main - Holdings", "Main Portfolio — Monthly Holding Statements"),
        ("transactions_main", "Main - Transactions", "Main Portfolio — Investment Transactions"),
        ("bank_transactions_main", "Main - Bank Ledger", "Main Portfolio — HDFC POA Bank Transactions"),
        ("realised_gain_loss_main", "Main - Realised G&L", "Main Portfolio — Realised Gain & Loss"),
        ("pms_executive_summary", "PMS - Exec Summary", "PMS (India Premier Opportunities) — Monthly Performance Bridge"),
        ("holdings_pms", "PMS - Holdings", "PMS — Monthly Holding Statements"),
        ("transactions_pms", "PMS - Transactions", "PMS — Equity & ETF Transactions"),
        ("bank_transactions_pms", "PMS - Bank Ledger", "PMS — Axis Bank Transactions"),
        ("realised_gain_loss_pms", "PMS - Realised G&L", "PMS — Realised Gain & Loss"),
    ]

    for ds_key, tab_name, title in sheet_specs:
        combined: List[Dict[str, Any]] = []
        for st in parsed_statements:
            combined.extend(st.get(ds_key, []))
        _write_table_sheet(wb, tab_name, title, f"Consolidated across {len(parsed_statements)} statements ({period_span})", combined)

    # 15. Validation & Metadata
    val_rows = []
    for st in parsed_statements:
        m = st["meta"]
        issues = m.get("validation_issues") or []
        val_rows.append({
            "Statement Month": m.get("statement_month"),
            "As On Date": m.get("as_on_date"),
            "File Name": m.get("file_name"),
            "Password Protected": "Yes" if m.get("password_protected") else "No",
            "Main Holdings Rows": len(st.get("holdings_main", [])),
            "Main Txns Rows": len(st.get("transactions_main", [])),
            "Main Bank Rows": len(st.get("bank_transactions_main", [])),
            "PMS Holdings Rows": len(st.get("holdings_pms", [])),
            "PMS Txns Rows": len(st.get("transactions_pms", [])),
            "PMS Bank Rows": len(st.get("bank_transactions_pms", [])),
            "PMS RGL Rows": len(st.get("realised_gain_loss_pms", [])),
            "Validation Status": m.get("validation_status"),
            "Notes": "; ".join(issues) if issues else "All reconciliation checks passed",
        })
    _write_table_sheet(
        wb,
        "Validation & Metadata",
        "Extraction Audit Log & Reconciliation Checks",
        "Automated verification of Holding Sums & Bank Ledgers against PDF Grand Totals",
        val_rows,
        total_match_keys=(),
    )

    wb.remove(default_ws)
    wb.save(output_xlsx)
    return output_xlsx


def export_per_month_workbooks(parsed_statements: List[Dict[str, Any]], by_month_dir: str) -> List[str]:
    """Create one neatly formatted Excel workbook per statement month."""
    os.makedirs(by_month_dir, exist_ok=True)
    paths: List[str] = []

    sheet_map = [
        ("executive_summary_asset_class", "Exec - Asset Class", "Portfolio Summary & XIRR"),
        ("executive_summary_net_receipts", "Exec - Net Receipts", "Net Receipts"),
        ("executive_summary_breakup_portfolio", "Exec - Breakup", "Breakup of Portfolio"),
        ("executive_summary_aum_by_account", "Exec - AUM", "Breakup of AUM"),
        ("holdings_main", "Main Holdings", "Main Holding Statement"),
        ("transactions_main", "Main Transactions", "Main Investment Transactions"),
        ("bank_transactions_main", "Main Bank", "Main Bank Ledger"),
        ("realised_gain_loss_main", "Main Realised G&L", "Main Realised Gain & Loss"),
        ("pms_executive_summary", "PMS Summary", "PMS Performance Bridge"),
        ("holdings_pms", "PMS Holdings", "PMS Holding Statement"),
        ("transactions_pms", "PMS Transactions", "PMS Transactions"),
        ("bank_transactions_pms", "PMS Bank", "PMS Bank Ledger"),
        ("realised_gain_loss_pms", "PMS Realised G&L", "PMS Realised Gain & Loss"),
    ]

    for st in parsed_statements:
        m = st["meta"]
        ym = m.get("statement_month", "unknown").replace("-", "_")
        m_name = m.get("month_name", "Month")
        yr = m.get("year", "")
        fname = f"{ym}_{m_name}_{yr}.xlsx"
        out_path = os.path.join(by_month_dir, fname)

        wb = openpyxl.Workbook()
        default_ws = wb.active
        for ds_key, tab, title in sheet_map:
            rows = st.get(ds_key, [])
            if not rows and "Realised" in tab:
                continue  # keep empty RGL out of monthly clutter unless transactions exist
            _write_table_sheet(
                wb,
                tab,
                f"{title} — {m_name} {yr}",
                f"Source: {m.get('file_name')} | As on: {m.get('as_on_date')}",
                rows,
            )
        wb.remove(default_ws)
        wb.save(out_path)
        paths.append(out_path)

    return paths
