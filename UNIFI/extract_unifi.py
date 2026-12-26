#!/usr/bin/env python3
"""
UNIFI Capital Fund Flow Extraction & Google Sheets Sync Tool

Parses `2019.03.11_Fund-Flow-Statement-since-inception.pdf` (2009-2019),
reconciles against PDF footer totals, exports normalized CSVs under
`G:\\My Drive\\Personal\\Family\\Amma\\UNIFI\\Extracted Data\\csv`,
and builds a formatted multi-tab workbook for Google Sheets.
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

DATA_ROOT = r"G:\My Drive\Personal\Family\Amma\UNIFI"
DEFAULT_PDF = os.path.join(DATA_ROOT, "2019.03.11_Fund-Flow-Statement-since-inception.pdf")
DEFAULT_OUTPUT_DIR = os.path.join(DATA_ROOT, "Extracted Data")
DEFAULT_SHEET_TITLE = "UNIFI_Consolidated_2009_2026"
DEFAULT_UNIFI_SHEET_ID = "1gm6nTy0I4UV1tXzyhHvr9pXJquWlUhEIqIedkexrJhY"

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
    "Dep / Inflow (INR)",
    "Expense / Stamp Duty (INR)",
    "Invested / Market Value (INR)",
    "Remaining Cash Balance (INR)",
}

UNIT_OR_NAV_COLS = {"Unit Balance", "NAV", "Units (+/-)", "Units Redeemed", "Allotment NAV", "Redemption NAV"}
PCT_OR_MULT_COLS = {"Net Post-Tax XIRR (SI) %", "Return %", "Profit Multiple"}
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
                elif h in INT_COLS:
                    c.number_format = "#,##0"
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
                ):
                    if val > 0:
                        c.font = POS_FONT
                    elif val < 0:
                        c.font = NEG_FONT
            else:
                c.alignment = Alignment(horizontal="left", vertical="center")

            if is_tot:
                c.fill = TOTAL_FILL
            elif h == "Status":
                if val == "PASSED":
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
        ws.column_dimensions[get_column_letter(c_idx)].width = min(max(max_len + 4, 12), 54)


def build_workbook(parsed: Dict[str, Any], aif_bundle: Dict[str, Any]) -> openpyxl.Workbook:
    wb = openpyxl.Workbook()
    default_ws = wb.active
    meta = parsed["meta"]
    period_str = f"{meta['period_from']} to {meta['period_to']}"

    _write_unifi_sheet(
        wb,
        "PMS-AIF-NewPMS Bridge",
        "UNIFI Capital — End-to-End Reconciliation Bridge (2009–2026)",
        (
            f"PMS 2283 (2009–2019) -> HYF AIF 3910356 (2013–2025, Post-Tax XIRR {aif_bundle['latest_xirr_pct']:.2f}%) "
            "-> New PMS 83387MFND (May 2025+)"
        ),
        aif_bundle["bridge"],
        total_match_keys=(),
    )
    _write_unifi_sheet(
        wb,
        "UNIFI AIF Timeline",
        "UNIFI High Yield Fund (AIF 3910356) — Multi-Year Valuation & Post-Tax XIRR",
        (
            f"Consolidated across {aif_bundle['statements_parsed']} monthly AIF statements (2021–2025), "
            "FY18-19 IT Certificate, & 01-May-2025 Full Redemption (Net of fund-level taxes & fees)"
        ),
        aif_bundle["aif_timeline"],
        total_match_keys=(),
    )
    _write_unifi_sheet(
        wb,
        "AIF Exit Settlement (May 25)",
        "UNIFI High Yield Fund — Final Full Redemption Settlement (01-May-2025)",
        "Source: FY25-26_Hema Sridharan_Redemption details & 2025.05.01_RedemptionNotice | Exact match to 30-Apr-2025 NAV",
        aif_bundle["aif_redemptions"],
    )
    _write_unifi_sheet(
        wb,
        "AIF Tranches & Ledger",
        "UNIFI High Yield Fund — All Subscriptions, Partial & Final Redemptions (2013–2025)",
        "Allotment & Redemption NAVs, Units, Cash Flows, and Corpus Changes across all 4 Series",
        aif_bundle["aif_unit_ledger"],
        total_match_keys=(),
    )
    _write_unifi_sheet(
        wb,
        "UNIFI AIF Fees (FY24-26)",
        "UNIFI High Yield Fund — Statutory SEBI Fee Disclosures (FY24-25 & FY25-26)",
        "Management + Performance Fee + 18% GST (deducted within fund NAV; no separate invoice)",
        aif_bundle["aif_fees"],
    )
    _write_unifi_sheet(
        wb,
        "UNIFI New PMS (83387MFND)",
        "UNIFI Capital — Account 132364 (83387MFND) Rollover & 2021 DP Note",
        "Funded 07-May-2025 with exact INR 5,51,66,683.44 from UNIFI AIF full exit",
        aif_bundle["new_pms"],
        total_match_keys=(),
    )
    _write_unifi_sheet(
        wb,
        "Summary & Reconciliation",
        "UNIFI Legacy PMS (2283) — Fund Flow Summary & Reconciliation (2009–2019)",
        (
            f"Client: Hema Sridharan (Code 2283 series) | Period: {period_str} | "
            f"Printed: {meta['generated_at']} | Validation: {meta['validation_status']}"
        ),
        parsed["reconciliation"],
        total_match_keys=(),
    )
    _write_unifi_sheet(
        wb,
        "Strategy Breakdown",
        "UNIFI Legacy PMS (2283) — Fund Flows by Account Code & Strategy",
        f"Summary across {meta['row_count']} transactions ({period_str}) | # = Stock capitalized/paidout",
        parsed["strategy_summary"],
    )
    _write_unifi_sheet(
        wb,
        "Daily Net Cash Flows",
        "UNIFI Legacy PMS (2283) — External Net Cash Flows by Date (Switches Netted)",
        "Same-day inter-strategy switches net to zero; shows true investor deposits (+) vs payouts (-)",
        parsed["daily_cash_flows"],
    )
    _write_unifi_sheet(
        wb,
        "Fund Flow Ledger (Raw)",
        "UNIFI Legacy PMS (2283) — Complete Fund Flow Statement Since Inception",
        f"All {meta['row_count']} rows from {meta['source_file']} | Exact match to Page 3 totals",
        parsed["transactions_with_total"],
    )

    wb.remove(default_ws)
    return wb


def create_gsheet_from_xlsx(xlsx_path: str, title: str, parent_id: Optional[str] = None) -> Optional[str]:
    """Upload a local .xlsx file to Google Drive converted directly into a Google Sheet."""
    cmd = [
        "gdrive",
        "mutate",
        "upload",
        xlsx_path,
        "--mime-type",
        "application/vnd.google-apps.spreadsheet",
        "--json",
    ]
    if parent_id:
        cmd.extend(["--parent", parent_id])

    proc = subprocess.run(cmd, capture_output=True, text=True)
    if proc.returncode != 0:
        logging.getLogger("unifi.extract").error(
            "Google Sheet creation failed (rc=%d): %s %s",
            proc.returncode,
            proc.stdout.strip(),
            proc.stderr.strip(),
        )
        return None
    try:
        info = json.loads(proc.stdout)
        sheet_id = info.get("id")
    except Exception:
        sheet_id = proc.stdout.strip()
    if sheet_id and os.path.splitext(os.path.basename(xlsx_path))[0] != title:
        subprocess.run(["gdrive", "mutate", "rename", sheet_id, title], capture_output=True, text=True)
    return sheet_id


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Extract UNIFI Capital fund flow PDF into CSVs and Google Sheets."
    )
    parser.add_argument("--pdf", default=DEFAULT_PDF, help="Path to UNIFI fund flow PDF")
    parser.add_argument("--output", default=DEFAULT_OUTPUT_DIR, help="Output folder for CSVs")
    parser.add_argument("--title", default=DEFAULT_SHEET_TITLE, help="Title for new Google Sheet")
    parser.add_argument("--gsheet-id", default=DEFAULT_UNIFI_SHEET_ID, help="Existing Google Sheet ID to update in-place")
    parser.add_argument("--create-new", action="store_true", help="Create a brand-new Google Sheet instead of updating --gsheet-id")
    parser.add_argument("--parent-id", default=None, help="Optional Google Drive folder ID")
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
    csv_dir = os.path.join(args.output, "csv")

    write_dict_csv(os.path.join(csv_dir, "unifi_reconciliation_summary.csv"), parsed["reconciliation"])
    write_dict_csv(os.path.join(csv_dir, "unifi_strategy_summary.csv"), parsed["strategy_summary"])
    write_dict_csv(os.path.join(csv_dir, "unifi_daily_net_cashflows.csv"), parsed["daily_cash_flows"])
    write_dict_csv(os.path.join(csv_dir, "unifi_fund_flow_ledger.csv"), parsed["transactions_raw"])
    write_dict_csv(os.path.join(csv_dir, "unifi_bridge_reconciliation.csv"), aif_bundle["bridge"])
    write_dict_csv(os.path.join(csv_dir, "unifi_aif_timeline.csv"), aif_bundle["aif_timeline"])
    write_dict_csv(os.path.join(csv_dir, "unifi_aif_unit_ledger.csv"), aif_bundle["aif_unit_ledger"])
    write_dict_csv(os.path.join(csv_dir, "unifi_aif_final_redemption.csv"), aif_bundle["aif_redemptions"])
    write_dict_csv(os.path.join(csv_dir, "unifi_aif_fees.csv"), aif_bundle["aif_fees"])
    write_dict_csv(os.path.join(csv_dir, "unifi_new_pms_83387mfnd.csv"), aif_bundle["new_pms"])

    wb = build_workbook(parsed, aif_bundle)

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
        fd, tmp_stage = tempfile.mkstemp(prefix="unifi_stage_", suffix=".xlsx")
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
            sheet_id = create_gsheet_from_xlsx(stage_path, args.title, parent_id=args.parent_id)
            sync_ok = bool(sheet_id)

    if tmp_stage and os.path.isfile(tmp_stage) and sync_ok:
        os.remove(tmp_stage)

    logger.info("-" * 72)
    logger.info("UNIFI PMS rows    : %d (Validation: %s)", parsed["meta"]["row_count"], parsed["meta"]["validation_status"])
    logger.info("UNIFI AIF stmts   : %d | Full Exit Post-Tax XIRR: %.2f%%", aif_bundle["statements_parsed"], aif_bundle["latest_xirr_pct"])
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
