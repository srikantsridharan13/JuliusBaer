#!/usr/bin/env python3
"""
Julius Baer Portfolio Statement Extraction Tool
Extracts all portfolio holdings, executive summaries, investment transactions,
bank ledgers, realised gains/losses, and PMS reports from password-protected
monthly PDF statements into neatly organized CSV and Excel files.

Uses Windows hidden `.DO_NOT_USE_*` cache files on disk (modeled on ExpenseAnalysis)
to avoid re-parsing already extracted PDFs on incremental runs.
"""

import os
import sys
import argparse
import logging
import tempfile
from typing import Any, Dict, List, Optional

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)

from core.pdf_reader import discover_folder_passwords, open_decrypted_pdf
from core.parser import parse_statement_pdf
from core.persistence import (
    PARSER_VERSION,
    load_cached_statement,
    save_cached_statement,
    save_summary_csv,
)
from core.exporters import (
    export_all_csvs,
    export_consolidated_excel,
    export_per_month_workbooks,
)
from core.gsheets_sync import sync_workbook_to_gsheet

DATA_ROOT = r"G:\My Drive\Personal\Family\Amma\Julius Baer"
DEFAULT_FOLDER = os.path.join(DATA_ROOT, "JuliusBaer Statements Summary", "2026")
DEFAULT_OUTPUT = os.path.join(DATA_ROOT, "Extracted Data", "2026_archive")


def setup_logging(verbose: bool = False) -> None:
    level = logging.DEBUG if verbose else logging.INFO
    logging.basicConfig(
        level=level,
        format="%(asctime)s [%(levelname)s] %(message)s",
        datefmt="%H:%M:%S",
    )


def build_summary_record(parsed: Dict[str, Any]) -> Dict[str, Any]:
    meta = parsed["meta"]
    ac_rows = parsed.get("executive_summary_asset_class", [])
    port_row = next((r for r in ac_rows if r.get("Asset Class") == "Portfolio"), {})
    pms_rows = parsed.get("pms_executive_summary", [])
    pms_mv = pms_rows[0].get("Closing Market Value") if pms_rows else None
    main_mv = port_row.get("Market Value")

    return {
        "Statement Month": meta.get("statement_month", ""),
        "Year": meta.get("year", ""),
        "Month": meta.get("month_name", ""),
        "As On Date": meta.get("as_on_date", ""),
        "File Name": meta.get("file_name", ""),
        "File Size": meta.get("file_size", ""),
        "Password Protected": "Yes" if meta.get("password_protected") else "No",
        "Password": meta.get("password", ""),
        "Successfully Parsed": "Yes" if meta.get("successfully_parsed") else "No",
        "Main Market Value": f"{main_mv:.2f}" if main_mv is not None else "",
        "PMS Market Value": f"{pms_mv:.2f}" if pms_mv is not None else "",
        "Total Portfolio Value": f"{main_mv:.2f}" if main_mv is not None else "",
        "Holdings Count": len(parsed.get("holdings_main", [])),
        "Transactions Count": len(parsed.get("transactions_main", [])),
        "Bank Entries Count": len(parsed.get("bank_transactions_main", [])),
        "PMS Holdings Count": len(parsed.get("holdings_pms", [])),
        "PMS Transactions Count": len(parsed.get("transactions_pms", [])),
        "Validation Status": meta.get("validation_status", ""),
    }


def run_extraction(
    statements_folder: str,
    output_dir: str,
    force: bool = False,
    verbose: bool = False,
) -> int:
    setup_logging(verbose)
    logger = logging.getLogger("jb_extract")

    statements_folder = os.path.abspath(statements_folder)
    output_dir = os.path.abspath(output_dir)

    if not os.path.isdir(statements_folder):
        logger.error(f"Statements folder not found: {statements_folder}")
        return 1

    pdf_files = sorted(
        f for f in os.listdir(statements_folder)
        if f.lower().endswith(".pdf") and not f.startswith("~")
    )
    if not pdf_files:
        logger.error(f"No PDF statements found in: {statements_folder}")
        return 1

    candidate_passwords = discover_folder_passwords(statements_folder)
    logger.info("=" * 72)
    logger.info("JULIUS BAER PORTFOLIO STATEMENT EXTRACTION")
    logger.info(f"Input folder : {statements_folder} ({len(pdf_files)} PDFs)")
    logger.info(f"Output folder: {output_dir}")
    logger.info("=" * 72)

    parsed_statements: List[Dict[str, Any]] = []
    summary_records: List[Dict[str, Any]] = []
    cache_hits = 0
    newly_parsed = 0

    for idx, fname in enumerate(pdf_files, start=1):
        pdf_path = os.path.join(statements_folder, fname)
        cached = None if force else load_cached_statement(statements_folder, pdf_path)

        if cached is not None:
            meta = cached["meta"]
            logger.info(
                f"[{idx}/{len(pdf_files)}] [CACHE HIT] {fname} -> "
                f"{meta.get('statement_month')} ({meta.get('validation_status')}) — skipped re-parsing"
            )
            parsed = cached
            cache_hits += 1
        else:
            logger.info(f"[{idx}/{len(pdf_files)}] [EXTRACTING] {fname}...")
            pdf_obj, is_enc, pwd = open_decrypted_pdf(pdf_path, candidate_passwords)
            try:
                parsed = parse_statement_pdf(
                    pdf_obj=pdf_obj,
                    pdf_path=pdf_path,
                    is_encrypted=is_enc,
                    password=pwd,
                    parser_version=PARSER_VERSION,
                )
            finally:
                pdf_obj.close()

            cache_path = save_cached_statement(statements_folder, fname, parsed)
            meta = parsed["meta"]
            logger.info(
                f"  -> Parsed {meta.get('statement_month')} | "
                f"Main Holdings={len(parsed['holdings_main'])}, "
                f"PMS Holdings={len(parsed['holdings_pms'])}, "
                f"Validation={meta.get('validation_status')} | "
                f"Cached: {os.path.basename(cache_path)}"
            )
            for iss in meta.get("validation_issues", []):
                logger.warning(f"  [VALIDATION] {fname}: {iss}")
            newly_parsed += 1

        parsed_statements.append(parsed)
        summary_records.append(build_summary_record(parsed))

    # Sort chronologically by statement_month
    parsed_statements.sort(key=lambda s: (s["meta"].get("statement_month", ""), s["meta"].get("file_name", "")))

    # Update hidden summary CSV
    summary_csv_path = save_summary_csv(statements_folder, summary_records)

    # Export neatly organized files
    csv_dir = os.path.join(output_dir, "csv")
    by_month_dir = os.path.join(output_dir, "by_month")
    consolidated_xlsx = os.path.join(output_dir, "Julius_Baer_2026_Consolidated.xlsx")

    csv_files = export_all_csvs(parsed_statements, csv_dir)
    monthly_files = export_per_month_workbooks(parsed_statements, by_month_dir)
    export_consolidated_excel(parsed_statements, consolidated_xlsx)

    logger.info("-" * 72)
    logger.info(f"Completed: {len(parsed_statements)} statements ({newly_parsed} parsed, {cache_hits} cached)")
    logger.info(f"Hidden summary DB  : {summary_csv_path}")
    logger.info(f"Consolidated Excel : {consolidated_xlsx}")
    logger.info(f"CSV tables ({len(csv_files):2d})    : {csv_dir}")
    logger.info(f"Monthly Excels ({len(monthly_files):2d}): {by_month_dir}")
    logger.info("=" * 72)
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Extract Julius Baer monthly portfolio statements into organized CSV files and optional Google Sheets."
    )
    parser.add_argument(
        "--folder",
        "-f",
        default=DEFAULT_FOLDER,
        help="Folder containing Julius Baer PDF statements and password file",
    )
    parser.add_argument(
        "--output",
        "-o",
        default=DEFAULT_OUTPUT,
        help="Destination folder for neatly organized CSV and Excel outputs",
    )
    parser.add_argument(
        "--gsheet-id",
        default=None,
        help="Optional Google Sheet ID to sync the consolidated workbook in-place",
    )
    parser.add_argument(
        "--force",
        action="store_true",
        help="Ignore hidden .DO_NOT_USE_* cache files and re-parse all PDFs",
    )
    parser.add_argument(
        "--verbose",
        "-v",
        action="store_true",
        help="Enable debug logging",
    )
    args = parser.parse_args()
    rc = run_extraction(
        statements_folder=args.folder,
        output_dir=args.output,
        force=args.force,
        verbose=args.verbose,
    )
    if rc == 0 and args.gsheet_id:
        xlsx_path = os.path.join(args.output, "Julius_Baer_2026_Consolidated.xlsx")
        if not sync_workbook_to_gsheet(xlsx_path, args.gsheet_id):
            return 1
    return rc


if __name__ == "__main__":
    sys.exit(main())
