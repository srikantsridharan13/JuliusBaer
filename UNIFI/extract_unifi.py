#!/usr/bin/env python3
"""
UNIFI Capital Complete Portfolio Extraction & Google Sheets Sync Tool (2009–2026)

Consolidates all three eras of Hema Sridharan's UNIFI Capital investments:
  1. Legacy PMS (Account 2283 series, 2009–2019)
  2. UNIFI High Yield Fund (Cat-III AIF 3910356, 2013–May 2025)
  3. Current UNIFI PMS Direct MF Account (132364 - 83387MFND, May 2025–Dec 2026)

Creates/updates a standalone UNIFI-only Google Sheet led by an Executive Summary tab
showing current status as of 28-Dec-2026 and the full 2009–2026 fund journey.
"""

import argparse
import csv
import json
import logging
import os
import subprocess
import sys
import tempfile
from typing import Any, Dict, List, Optional, Sequence

import openpyxl
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
REPO_ROOT = os.path.dirname(SCRIPT_DIR)
if REPO_ROOT not in sys.path:
    sys.path.insert(0, REPO_ROOT)

from core.exporters import (
    BODY_FONT,
    BOLD_FONT,
    HEADER_FONT,
    NAVY_FILL,
    NEG_FONT,
    PASS_FILL,
    POS_FONT,
    SUBTITLE_FONT,
    THIN_BORDER,
    TITLE_FONT,
    TOTAL_FILL,
    WARN_FILL,
    ZEBRA_FILL,
)
from core.gsheets_sync import sync_workbook_to_gsheet
from UNIFI.aif_and_pms_parser import collect_all_unifi_aif_and_bridge
from UNIFI.fund_flow_parser import parse_fund_flow_pdf
from UNIFI.pms_2025_2026_parser import parse_current_pms_suite

DATA_ROOT = r"G:\My Drive\Personal\Family\Amma\UNIFI"
DEFAULT_PDF = os.path.join(DATA_ROOT, "2019.03.11_Fund-Flow-Statement-since-inception.pdf")
DEFAULT_OUTPUT_DIR = os.path.join(DATA_ROOT, "Extracted Data")
DEFAULT_SHEET_TITLE = "UNIFI_Portfolio_Master_2009_2026"

CURRENCY_COLS = {
    "Initial Fund",
    "Additional Fund",
    "Capital Payout",
    "Profit Payout",
    "Profits Renewed",
    "Inter a/c Transfers",
    "Net Cash Flow",
    "Cumulative Net Cash Outlay",
    "Parsed Sum (INR)",
    "PDF Footer Total (INR)",
    "Variance (INR)",
    "Source / Origin (INR)",
    "Destination / Target (INR)",
    "Remaining Cost (INR)",
    "Market Value (Post-Tax INR)",
    "Unrealised Gain (INR)",
    "Cum. Cash Withdrawals (INR)",
    "Total Wealth Created (INR)",
    "Cash Flow (INR)",
    "Corpus Impact (INR)",
    "Redemption Out of Corpus (INR)",
    "Redemption Out of Profit (INR)",
    "Total Redemption Amount (INR)",
    "Basic Mgmt Fee (INR)",
    "Basic Perf Fee (INR)",
    "GST @ 18% (INR)",
    "Total AIF Fee Incl. GST (INR)",
    "Capital Invested (INR)",
    "Expenses / Stamp Duty (INR)",
    "Market Value (INR)",
    "Net Gain (INR)",
    "Amount (INR)",
    "Running Cash (INR)",
    "Scheme MV (INR Lakhs)",
    "Period Start Cost",
    "Period Start Market Value",
    "Period End Cost",
    "Period End Market Value",
    "Fund withdrawals",
}

UNIT_OR_NAV_COLS = {
    "Unit Balance",
    "NAV",
    "Units (+/-)",
    "Units Redeemed",
    "Allotment NAV",
    "Redemption NAV",
    "# Units",
}

PCT_OR_MULT_COLS = {
    "Net Post-Tax XIRR (SI) %",
    "Return %",
    "Profit Multiple",
    "Portfolio",
    "Benchmark (CRISILCREDIT)",
    "% of Net Assets",
    "Jan", "Feb", "Mar", "Apr", "May", "Jun",
    "Jul", "Aug", "Sep", "Oct", "Nov", "Dec", "Year",
}

INT_COLS = {"Row #", "Txn Count", "Row Count", "Tranches Held", "Quantity / Units"}


def setup_logging() -> None:
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
        datefmt="%H:%M:%S",
    )


def write_dict_csv(path: str, rows: List[Dict[str, Any]]) -> str:
    os.makedirs(os.path.dirname(path), exist_ok=True)
    if not rows:
        with open(path, "w", newline="", encoding="utf-8-sig") as f:
            f.write("")
        return path
    cols = list(rows[0].keys())
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=cols)
        writer.writeheader()
        for row in rows:
            writer.writerow({k: ("" if row.get(k) is None else row.get(k)) for k in cols})
    return path


def _build_executive_summary_rows(
    pms_meta: Dict[str, Any],
    pms_daily_rows: List[Dict[str, Any]],
    aif_bundle: Dict[str, Any],
    cur_pms: Dict[str, Any],
) -> List[Dict[str, Any]]:
    st = cur_pms["current_status"]
    non_gt_daily = [r for r in pms_daily_rows if r.get("Trans. Date") != "Grand Total"]
    p1 = [r for r in non_gt_daily if r["Trans. Date"] <= "2013-05-31"]
    p1_in = round(sum(r["Net Cash Flow"] for r in p1 if r["Net Cash Flow"] > 0), 2)
    p1_out = round(sum(abs(r["Net Cash Flow"]) for r in p1 if r["Net Cash Flow"] < 0), 2)
    p1_net = round(p1_in - p1_out, 2)
    p4_nav = round(st["current_mv"] / st["units_held"], 4) if st["units_held"] else 0.0
    p4_tax_ltcg = round(st["net_gain"] * 0.1495, 2)
    p4_tax_slab = round(st["net_gain"] * 0.3588, 2)

    return [
        {
            "Period": "2009-11-05 to 2013-05-31",
            "Portfolio Structure": "Single Account — Multi-Strategy Discretionary Equity PMS (Account 2283 series)",
            "Fund Type": "Equity PMS (Strategies: AL, TR, CL, IS, S0, OT, RB)",
            "Folio #": "PMS 2283 / 2283A / 2283B / 2283C / 2283D / 2283R | HDFC 00042030001489",
            "Period Start Cost": 0.00,
            "Period Start Market Value": 0.00,
            "NAV": "N/A (Non-unitized PMS)",
            "# Units": "N/A",
            "Period End Cost": p1_net,
            "Period End Market Value": "N/A (Flow-only PDF)",
            "Fund withdrawals": p1_out,
            "XIRR (Post-tax and post-expenses)": "N/A (No 2013-05-31 MV)",
            "Notes": (
                f"Initial INR 10L on 2009-11-05; cumulative external deposits INR {p1_in:,.2f}, payouts INR {p1_out:,.2f} "
                f"(net capital INR {p1_net:,.2f}) prior to HYF AIF launch."
            ),
        },
        {
            "Period": "2013-06-01 to 2019-03-31",
            "Portfolio Structure": "Dual Concurrent Accounts — Legacy Equity PMS (2283 wind-down) + Fund-Taxed AIF (3910356)",
            "Fund Type": "Equity PMS (2283) + Category III Credit/Arbitrage AIF (Unifi High Yield Fund)",
            "Folio #": "PMS: 2283/A/E/R (DP 1203920000011983) | AIF: 3910356 / Folio 11274416 (Client 1610063)",
            "Period Start Cost": p1_net,
            "Period Start Market Value": "N/A (2283 flow-only; AIF INR 0)",
            "NAV": "102.4889 / 107.7531 / 113.6577 (AIF allotments)",
            "# Units": 202211.8512,
            "Period End Cost": 21400000.00,
            "Period End Market Value": 34628967.00,
            "Fund withdrawals": 5770000.00,
            "XIRR (Post-tax and post-expenses)": "9.15% (AIF 3910356 only)",
            "Notes": (
                "Jun 2013 carved INR 1.00 Cr out of PMS 2283 payouts into HYF AIF Tranche 1 (excluded from external withdrawals above) + INR 1.14 Cr new external capital. "
                "2283 added INR 28.43 L (2015), paid INR 47.70 L (2016–18), leaving INR 3,77,436.70 cash (11-Mar-19) + 280 Vedanta sh. AIF Value from IT Cert FY18-19 (Trust PAN AAATU4955E paid tax)."
            ),
        },
        {
            "Period": "2019-04-01 to 2025-05-01",
            "Portfolio Structure": "Single Active Mandate — Category III Credit & Event-Arbitrage AIF (3910356)",
            "Fund Type": "Category III AIF (Unifi High Yield Fund: ~86% NBFC Credit Debt, 3–14% Event Arb, ~10% Cash; 0–3% Dir. Eq)",
            "Folio #": "AIF 3910356 / Folio 11274416 (Series JUN 2013, DEC 2013, AUG 2014, APR 2019) | Trust AAATU4955E",
            "Period Start Cost": 21400000.00,
            "Period Start Market Value": 34628967.00,
            "NAV": "261.2343 – 263.6417 (01-May-25 Exit)",
            "# Units": 210461.6530,
            "Period End Cost": 23308170.38,
            "Period End Market Value": 55166683.44,
            "Fund withdrawals": 1500000.00,
            "XIRR (Post-tax and post-expenses)": "7.26% (Full 2013–25 AIF: 8.13%)",
            "Notes": (
                "Added INR 26.60 L (Series Apr 2019) on 01-Apr-2019; withdrew INR 15.00 L in 2021. Trust paid ~35.88% annual tax & fees (FY24-26 SEBI: INR 6.92 L incl. GST) inside NAV. "
                "Full exit 01-May-2025 settled Corpus INR 2.33 Cr + Net Profit INR 3.19 Cr = INR 5,51,66,683.44 (rolled 100% into Period 4)."
            ),
        },
        {
            "Period": "2025-05-07 to 2026-12-28",
            "Portfolio Structure": "Single Account (Current Status) — Direct Non-Discretionary MF PMS (132364 / 83387MFND)",
            "Fund Type": "Dynamic Asset Allocation MF (Unifi DAAF Direct Growth: 57.9% Debt, 35.2% Hedged Arb, 0.4% Net Eq, 6.5% Cash)",
            "Folio #": "PMS 132364 / 83387MFND | CDSL 1301240005627930MFND | UFDAFDG-GR | HDFC 50200106939300",
            "Period Start Cost": st["capital_invested"],
            "Period Start Market Value": st["capital_invested"],
            "NAV": p4_nav,
            "# Units": st["units_held"],
            "Period End Cost": st["capital_invested"],
            "Period End Market Value": st["current_mv"],
            "Fund withdrawals": 0.00,
            "XIRR (Post-tax and post-expenses)": "6.81% (>24m LTCG @14.95%) / 5.16% (<24m slab @35.88%) [7.98% Pre-Tax]",
            "Notes": (
                f"CURRENT LIVE STATUS (600 days): +INR {st['net_gain']:,.2f} unrealised gain ({st['twrr_si']:.2f}% TWRR, 20/20 pos. mos., {st['std_dev']:.2f}% StdDev, Direct TER 0.79%, stamp duty INR 2,758.20). "
                f"Tax deferred until redemption: est. INR {p4_tax_ltcg:,.0f} if held >07-May-2027 (14.95% LTCG) vs INR {p4_tax_slab:,.0f} if sold <24m."
            ),
        },
        {
            "Period": "Grand Total (2013-06-01 to 2026-12-28 Continuum)",
            "Portfolio Structure": "End-to-End Continuity: Category III AIF (2013–25) -> Direct MF PMS (2025–26)",
            "Fund Type": "Fund-Taxed Credit/Arbitrage AIF rolled 100% into Tax-Deferred Direct Hybrid MF",
            "Folio #": "3910356 / 11274416 -> 132364 / 83387MFND / UFDAFDG-GR",
            "Period Start Cost": 24060000.00,
            "Period Start Market Value": 24060000.00,
            "NAV": p4_nav,
            "# Units": st["units_held"],
            "Period End Cost": st["capital_invested"],
            "Period End Market Value": st["current_mv"],
            "Fund withdrawals": 1500000.00,
            "XIRR (Post-tax and post-expenses)": "7.95% (>24m LTCG) / 7.74% (<24m slab) [8.10% Pre-P4-Tax]",
            "Notes": (
                "Excl. Legacy 2283 wind-down (which withdrew INR 14,56,367.09 more than deposited across 2009–19): INR 2.406 Cr AIF gross capital produced INR 15 L cash + "
                f"INR {st['current_mv']/1e7:.2f} Cr live value (+INR {1500000 + st['current_mv'] - 24060000 - p4_tax_ltcg:,.0f} net after >24m LTCG tax)."
            ),
        },
    ]


def _write_unifi_sheet(
    wb: openpyxl.Workbook,
    sheet_title: str,
    banner_title: str,
    banner_subtitle: str,
    rows: List[Dict[str, Any]],
    total_match_keys: Sequence[str] = ("Grand Total",),
) -> None:
    ws = wb.create_sheet(title=sheet_title[:31])
    ws.views.sheetView[0].showGridLines = True

    ws["A1"] = banner_title
    ws["A1"].font = TITLE_FONT
    ws["A2"] = banner_subtitle
    ws["A2"].font = SUBTITLE_FONT

    if not rows:
        ws["A4"] = "No records available."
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
        is_tot = any(str(rec.get(k, "")).strip() in total_match_keys for k in headers[:2])
        for c_idx, h in enumerate(headers, start=1):
            c = ws.cell(row=r_idx, column=c_idx)
            val = rec.get(h)
            c.value = val
            c.font = BOLD_FONT if is_tot else BODY_FONT
            c.border = THIN_BORDER

            if isinstance(val, (int, float)):
                if h in CURRENCY_COLS and not (
                    isinstance(val, int) and rec.get("Metric / Column") == "Total Transactions Parsed"
                ):
                    c.number_format = '#,##0.00;(#,##0.00);"-"'
                    c.alignment = Alignment(horizontal="right", vertical="center")
                elif h in UNIT_OR_NAV_COLS:
                    c.number_format = '#,##0.0000;(#,##0.0000);"-"'
                    c.alignment = Alignment(horizontal="right", vertical="center")
                elif h in PCT_OR_MULT_COLS:
                    c.number_format = "0.00"
                    c.alignment = Alignment(horizontal="right", vertical="center")
                else:
                    c.number_format = "#,##0"
                    c.alignment = Alignment(horizontal="right", vertical="center")

                if h in (
                    "Net Cash Flow",
                    "Cumulative Net Cash Outlay",
                    "Profits Renewed",
                    "Unrealised Gain (INR)",
                    "Total Wealth Created (INR)",
                    "Cash Flow (INR)",
                    "Redemption Out of Profit (INR)",
                    "Net Gain (INR)",
                ):
                    if val > 0:
                        c.font = POS_FONT
                    elif val < 0:
                        c.font = NEG_FONT
            else:
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=(len(str(val or "")) > 55))

            if is_tot:
                c.fill = TOTAL_FILL
            elif h == "Status":
                if val in ("PASSED", "VERIFIED"):
                    c.fill = PASS_FILL
                elif val in ("MISMATCH", "CHECK"):
                    c.fill = WARN_FILL
            elif r_offset % 2 == 0:
                c.fill = ZEBRA_FILL

    ws.freeze_panes = f"A{header_row + 1}"
    last_col_letter = get_column_letter(len(headers))
    ws.auto_filter.ref = f"A{header_row}:{last_col_letter}{header_row + len(rows)}"

    for c_idx, h in enumerate(headers, start=1):
        max_len = len(str(h))
        for rec in rows:
            v = rec.get(h)
            if v is not None:
                s = f"{v:,.2f}" if isinstance(v, float) else str(v)
                if len(s) > max_len:
                    max_len = len(s)
        ws.column_dimensions[get_column_letter(c_idx)].width = min(max(max_len + 4, 12), 58)


def build_workbook(
    parsed: Dict[str, Any],
    aif_bundle: Dict[str, Any],
    cur_pms: Dict[str, Any],
    exec_rows: List[Dict[str, Any]],
) -> openpyxl.Workbook:
    wb = openpyxl.Workbook()
    default_ws = wb.active
    meta = parsed["meta"]
    period_str = f"{meta['period_from']} to {meta['period_to']}"
    st = cur_pms["current_status"]

    _write_unifi_sheet(
        wb,
        "Executive Summary",
        "UNIFI Capital Portfolio — Non-Overlapping Period Executive Summary (2009–2026)",
        (
            f"Current Status (28-Dec-2026): INR {st['current_mv']:,.2f} (+INR {st['net_gain']:,.2f} pre-tax gain | 6.81% >24m LTCG post-tax IRR) | "
            "13.6-Yr Continuum (2013–26): 7.95% Post-Tax XIRR"
        ),
        exec_rows,
        total_match_keys=("Grand Total (2013-06-01 to 2026-12-28 Continuum)",),
    )
    _write_unifi_sheet(
        wb,
        "Current PMS (83387MFND)",
        "UNIFI Current PMS (132364 - 83387MFND) — Valuation History (May 2025 – Dec 2026)",
        "Holding: 5,430,749.264 units Unifi Dynamic Asset Allocation Fund - Direct Growth (CDSL 1301240005627930MFND)",
        cur_pms["pms_snapshots"],
        total_match_keys=(),
    )
    _write_unifi_sheet(
        wb,
        "Current PMS Risk & TWRR",
        "UNIFI Current PMS (132364 - 83387MFND) — Benchmark & Risk Analytics (28-Dec-2026)",
        "Source: 2026.12.29_G132364_PerformanceDashboard6150GT.xlsx & CapitalSummaryNew6146GT.xlsx (After fees & expenses)",
        cur_pms["perf_metrics"],
        total_match_keys=(),
    )
    _write_unifi_sheet(
        wb,
        "PMS Monthly Returns (CY25-26)",
        "UNIFI Current PMS — Monthly Time-Weighted Returns (May 2025 – Dec 2026)",
        "20 out of 20 positive months since inception (+4.93% CY25 partial; +8.12% CY26 through Dec 28)",
        cur_pms["monthly_twrr"],
        total_match_keys=(),
    )
    _write_unifi_sheet(
        wb,
        "DAAF Underlying Mix (Oct 26)",
        "Unifi Dynamic Asset Allocation Fund — Underlying Asset Mix (31-Oct-2026)",
        "Tier II Benchmark: 55% CRISIL Composite Credit Risk + 40% CRISIL Arbitrage + 5% BSE 200 TRI | Direct TER: 0.79%",
        cur_pms["daaf_mix"],
        total_match_keys=("Grand Total Scheme AUM (31-Oct-2026)",),
    )
    _write_unifi_sheet(
        wb,
        "PMS Bank & Capital Ledger",
        "UNIFI Current PMS — Bank Book, Capital Register & Security Ledger (May 2025 – Dec 2026)",
        "Custodian HDFC A/c 50200106939300 | Exact INR 5,51,66,683.44 rollover from HYF exit",
        cur_pms["pms_ledger"],
        total_match_keys=(),
    )
    _write_unifi_sheet(
        wb,
        "2009-2026 Lifecycle Bridge",
        "UNIFI Capital — End-to-End Reconciliation Bridge (2009–2026)",
        f"Legacy PMS 2283 -> HYF AIF 3910356 ({aif_bundle['latest_xirr_pct']:.2f}% Post-Tax XIRR) -> Direct MF PMS 83387MFND",
        aif_bundle["bridge"],
        total_match_keys=(),
    )
    _write_unifi_sheet(
        wb,
        "HYF AIF Timeline (2013-25)",
        "UNIFI High Yield Fund (AIF 3910356) — Multi-Year Valuation & Post-Tax XIRR",
        f"Across {aif_bundle['statements_parsed']} AIF statements (2021–2025), FY18-19 IT Cert, & 01-May-2025 Full Exit",
        aif_bundle["aif_timeline"],
        total_match_keys=(),
    )
    _write_unifi_sheet(
        wb,
        "HYF Exit Settlement (May 25)",
        "UNIFI High Yield Fund — Final Full Redemption Settlement (01-May-2025)",
        "Corpus INR 2,33,08,170.38 + Post-Tax Profit INR 3,18,58,513.06 = INR 5,51,66,683.44",
        aif_bundle["aif_redemptions"],
    )
    _write_unifi_sheet(
        wb,
        "HYF Tranches & Ledger",
        "UNIFI High Yield Fund — All Subscriptions, Partial & Final Redemptions (2013–2025)",
        "Exact allotment/redemption NAVs, unit balances, and cost-basis adjustments",
        aif_bundle["aif_unit_ledger"],
        total_match_keys=(),
    )
    _write_unifi_sheet(
        wb,
        "HYF AIF Fees (FY24-26)",
        "UNIFI High Yield Fund — Statutory SEBI Fee Disclosures (FY24-25 & FY25-26)",
        "Deducted inside fund NAV (no separate invoice)",
        aif_bundle["aif_fees"],
    )
    _write_unifi_sheet(
        wb,
        "Legacy PMS Summary (09-19)",
        "UNIFI Legacy PMS (2283) — Footer Reconciliation & Strategy Breakdown (2009–2019)",
        f"100 rows ({period_str}) | Exact PDF Page 3 totals match: {meta['validation_status']}",
        parsed["strategy_summary"],
    )
    _write_unifi_sheet(
        wb,
        "Legacy PMS Daily Flows (09-19)",
        "UNIFI Legacy PMS (2283) — External Net Cash Flows by Date (Switches Netted)",
        "Same-day inter-strategy switches net to zero; reveals exact Jun 2013 INR 1.00 Cr HYF carve-out",
        parsed["daily_cash_flows"],
    )
    _write_unifi_sheet(
        wb,
        "Legacy PMS Raw Ledger (09-19)",
        "UNIFI Legacy PMS (2283) — Complete Fund Flow Statement Since Inception",
        f"All {meta['row_count']} rows from {meta['source_file']} | # = Stock capitalized/paidout",
        parsed["transactions_with_total"],
    )

    wb.remove(default_ws)
    return wb


def create_gsheet_from_xlsx(xlsx_path: str, title: str, parent_id: Optional[str] = None) -> Optional[str]:
    """Upload/create a brand-new Google Sheet cleanly via gsheets create + gdrive update."""
    # Create empty Google Sheet first via sheets.googleapis.com, then populate all tabs in-place
    proc_c = subprocess.run(["gsheets", "mutate", "create", "--title", title, "--json"], capture_output=True, text=True)
    if proc_c.returncode != 0:
        logging.getLogger("unifi.extract").error(
            "Google Sheet creation failed (rc=%d): %s %s", proc_c.returncode, proc_c.stdout.strip(), proc_c.stderr.strip()
        )
        return None
    m_id = None
    try:
        m_id = json.loads(proc_c.stdout).get("id")
    except Exception:
        for tok in proc_c.stdout.split():
            if len(tok) > 25 and tok.isalnum():
                m_id = tok
                break
    if m_id and sync_workbook_to_gsheet(xlsx_path, m_id):
        return m_id
    return m_id


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Extract complete UNIFI Capital 2009–2026 history into CSVs and Google Sheets."
    )
    parser.add_argument("--pdf", default=DEFAULT_PDF, help="Path to UNIFI 2009-2019 fund flow PDF")
    parser.add_argument("--output", default=DEFAULT_OUTPUT_DIR, help="Output folder for CSVs")
    parser.add_argument("--title", default=DEFAULT_SHEET_TITLE, help="Title for UNIFI Google Sheet")
    parser.add_argument("--gsheet-id", default=None, help="Existing Google Sheet ID to update in-place")
    parser.add_argument("--create-new", action="store_true", help="Create a brand-new Google Sheet")
    parser.add_argument("--no-gsheets", action="store_true", help="Skip Google Sheet upload/update")
    parser.add_argument("--export-xlsx", action="store_true", help="Save a local .xlsx copy")
    parser.add_argument("--stage-xlsx", default=None, help="Optional staging .xlsx path")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    setup_logging()
    logger = logging.getLogger("unifi.extract")

    parsed = parse_fund_flow_pdf(args.pdf)
    data_root = os.path.dirname(os.path.abspath(args.pdf))
    aif_bundle = collect_all_unifi_aif_and_bridge(
        data_root=data_root,
        pms_meta=parsed["meta"],
        pms_daily_rows=parsed["daily_cash_flows"],
    )
    cur_pms = parse_current_pms_suite(data_root)
    exec_rows = _build_executive_summary_rows(
        pms_meta=parsed["meta"],
        pms_daily_rows=parsed["daily_cash_flows"],
        aif_bundle=aif_bundle,
        cur_pms=cur_pms,
    )

    csv_dir = os.path.join(args.output, "csv")
    write_dict_csv(os.path.join(csv_dir, "unifi_executive_summary.csv"), exec_rows)
    write_dict_csv(os.path.join(csv_dir, "unifi_current_pms_snapshots.csv"), cur_pms["pms_snapshots"])
    write_dict_csv(os.path.join(csv_dir, "unifi_current_pms_metrics.csv"), cur_pms["perf_metrics"])
    write_dict_csv(os.path.join(csv_dir, "unifi_current_pms_monthly_twrr.csv"), cur_pms["monthly_twrr"])
    write_dict_csv(os.path.join(csv_dir, "unifi_daaf_underlying_mix.csv"), cur_pms["daaf_mix"])
    write_dict_csv(os.path.join(csv_dir, "unifi_current_pms_ledger.csv"), cur_pms["pms_ledger"])
    write_dict_csv(os.path.join(csv_dir, "unifi_reconciliation_summary.csv"), parsed["reconciliation"])
    write_dict_csv(os.path.join(csv_dir, "unifi_strategy_summary.csv"), parsed["strategy_summary"])
    write_dict_csv(os.path.join(csv_dir, "unifi_daily_net_cashflows.csv"), parsed["daily_cash_flows"])
    write_dict_csv(os.path.join(csv_dir, "unifi_fund_flow_ledger.csv"), parsed["transactions_raw"])
    write_dict_csv(os.path.join(csv_dir, "unifi_bridge_reconciliation.csv"), aif_bundle["bridge"])
    write_dict_csv(os.path.join(csv_dir, "unifi_aif_timeline.csv"), aif_bundle["aif_timeline"])
    write_dict_csv(os.path.join(csv_dir, "unifi_aif_unit_ledger.csv"), aif_bundle["aif_unit_ledger"])
    write_dict_csv(os.path.join(csv_dir, "unifi_aif_final_redemption.csv"), aif_bundle["aif_redemptions"])
    write_dict_csv(os.path.join(csv_dir, "unifi_aif_fees.csv"), aif_bundle["aif_fees"])

    wb = build_workbook(parsed, aif_bundle, cur_pms, exec_rows)

    tmp_stage: Optional[str] = None
    out_xlsx: Optional[str] = None
    if args.export_xlsx:
        os.makedirs(args.output, exist_ok=True)
        out_xlsx = os.path.join(args.output, f"{args.title}.xlsx")
        wb.save(out_xlsx)
        stage_path = out_xlsx
    elif args.stage_xlsx:
        os.makedirs(os.path.dirname(os.path.abspath(args.stage_xlsx)), exist_ok=True)
        wb.save(args.stage_xlsx)
        stage_path = args.stage_xlsx
    else:
        fd, tmp_stage = tempfile.mkstemp(prefix="unifi_master_", suffix=".xlsx")
        os.close(fd)
        wb.save(tmp_stage)
        stage_path = tmp_stage

    sheet_id: Optional[str] = None
    sync_ok = True
    if not args.no_gsheets:
        if args.gsheet_id and not args.create_new:
            sync_ok = sync_workbook_to_gsheet(stage_path, args.gsheet_id)
            sheet_id = args.gsheet_id if sync_ok else None
        else:
            sheet_id = create_gsheet_from_xlsx(stage_path, args.title)
            sync_ok = bool(sheet_id)

    if tmp_stage and os.path.isfile(tmp_stage) and sync_ok:
        os.remove(tmp_stage)

    logger.info("-" * 72)
    logger.info("UNIFI Legacy PMS  : %d rows (%s)", parsed["meta"]["row_count"], parsed["meta"]["validation_status"])
    logger.info("UNIFI HYF AIF     : %d stmts | Full Exit XIRR %.2f%%", aif_bundle["statements_parsed"], aif_bundle["latest_xirr_pct"])
    logger.info("UNIFI Current PMS : INR %s (IRR %.2f%% | 2009/2013-26 XIRR %.2f%%)", f"{cur_pms['current_status']['current_mv']:,.2f}", cur_pms["current_status"]["xirr_si"], cur_pms["current_status"]["combined_13_26_xirr"])
    logger.info("CSVs exported     : %s", csv_dir)
    if out_xlsx:
        logger.info("Local workbook    : %s", out_xlsx)
    elif args.stage_xlsx:
        logger.info("Staged workbook   : %s", args.stage_xlsx)
    if sheet_id:
        logger.info("Google Sheet      : https://docs.google.com/spreadsheets/d/%s/edit", sheet_id)
    logger.info("=" * 72)
    return 0 if sync_ok else 1


if __name__ == "__main__":
    sys.exit(main())
