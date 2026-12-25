#!/usr/bin/env python3
"""
Multi-Year Julius Baer Extraction Pipeline (2019–2026)
Systematically discovers, decrypts, deduplicates, caches (via hidden `.DO_NOT_USE_*` files),
parses, and consolidates ALL monthly statements under:
  - G:\\My Drive\\Personal\\Family\\Amma\\Julius Baer\\JuliusBaer Statements Summary (2020–2026 + statements.zip)
Plus ingests all FY20-21..FY24-25 Annual Transaction, Realised G&L, Bank Book, and Income Excel files,
and the True North Credit Opportunities Fund I (Folio 241) Statement of Account PDF.

Outputs normalized CSVs to `<DATA_ROOT>\\Extracted Data\\all_years\\csv` and syncs the
consolidated workbook directly to Google Sheets (no persistent local .xlsx unless `--export-xlsx`).
"""

import os
import sys
import re
import csv
import json
import argparse
import tempfile
import zipfile
import logging
from typing import Any, Dict, List, Optional, Tuple

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)

from core.pdf_reader import discover_folder_passwords, open_decrypted_pdf
from core.parser import parse_statement_pdf
from core.persistence import make_file_hidden, unhide_file, SUMMARY_COLUMNS
from core.fy_excel_reader import (
    read_fy_transactions,
    read_fy_realised_gl,
    read_fy24_25_bank_and_income,
)
from core.truenorth_reader import read_truenorth_soa
from core.gsheets_sync import DEFAULT_MULTIYEAR_SHEET_ID, sync_workbook_to_gsheet
from core.exporters import (
    DATASET_NAMES,
    export_all_csvs,
    _write_table_sheet,
)
import openpyxl

DATA_ROOT = r"G:\My Drive\Personal\Family\Amma\Julius Baer"
SUMMARY_ROOT = os.path.join(DATA_ROOT, "JuliusBaer Statements Summary")
CACHE_DIR = os.path.join(DATA_ROOT, "Extracted Data", ".cache_all_years")
ZIP_EXTRACT_DIR = os.path.join(CACHE_DIR, "zip_pdfs")
OUTPUT_DIR = os.path.join(DATA_ROOT, "Extracted Data", "all_years")

MULTIYEAR_PARSER_VERSION = "2.0"

SKIP_PATTERNS = (
    "blank",
    "eqsttann",
    "eqsttcov",
    "annualglobalstatement",
    "jbwa_pms_monthly_bank_book",
    "pms_report_2025.q4",
    "30023853_soh",
    "performance summary report",
    "advance_tax_computation",
    "11-feb-2021",
    "apr 22 to till date",
    "april_2022",
    "monthly statement - july 2025",
    "2025.07.31_l313999",
    "2020.07_l313999",
    "_unlocked.pdf",
)


def setup_logging():
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
        datefmt="%H:%M:%S",
    )


def ensure_zip_pdfs_extracted() -> List[str]:
    """Extract PDFs from statements.zip into internal cache dir (never modifying source zip)."""
    zip_path = os.path.join(SUMMARY_ROOT, "statements.zip")
    extracted: List[str] = []
    if not os.path.isfile(zip_path):
        return extracted
    os.makedirs(ZIP_EXTRACT_DIR, exist_ok=True)
    with zipfile.ZipFile(zip_path, "r") as zf:
        for member in zf.namelist():
            if member.lower().endswith(".pdf"):
                out_p = os.path.join(ZIP_EXTRACT_DIR, os.path.basename(member))
                if not os.path.isfile(out_p):
                    with open(out_p, "wb") as f:
                        f.write(zf.read(member))
                extracted.append(out_p)
    return extracted


def collect_candidate_pdfs() -> List[Tuple[str, str]]:
    """Return list of (source_label, pdf_path) across Summary 2020..2026 and statements.zip."""
    candidates: List[Tuple[str, str]] = []

    # 1. Summary Root 2020..2026 subfolders
    for yr in ("2020", "2021", "2022", "2023", "2024", "2025", "2026"):
        d = os.path.join(SUMMARY_ROOT, yr)
        if not os.path.isdir(d):
            continue
        for fn in sorted(os.listdir(d)):
            if not fn.lower().endswith(".pdf"):
                continue
            low = fn.lower()
            if any(pat in low for pat in SKIP_PATTERNS):
                continue
            candidates.append((f"Summary/{yr}", os.path.join(d, fn)))

    # 2. statements.zip
    for fp in sorted(ensure_zip_pdfs_extracted()):
        candidates.append(("statements.zip", fp))

    return candidates


def get_cache_path(source_label: str, pdf_filename: str) -> str:
    stem = os.path.splitext(pdf_filename)[0]
    safe = "".join(c if c.isalnum() or c in ("-", "_") else "_" for c in f"{source_label}_{stem}")
    return os.path.join(CACHE_DIR, f".DO_NOT_USE_julius_baer_{safe}.json")


def load_cache(cache_path: str, pdf_path: str) -> Optional[Dict[str, Any]]:
    if not os.path.isfile(cache_path):
        return None
    try:
        with open(cache_path, "r", encoding="utf-8") as f:
            data = json.load(f)
        m = data.get("meta", {})
        if m.get("parser_version") != MULTIYEAR_PARSER_VERSION:
            return None
        if m.get("file_size") != os.path.getsize(pdf_path):
            return None
        return data
    except Exception:
        return None


def save_cache(cache_path: str, data: Dict[str, Any]) -> None:
    os.makedirs(os.path.dirname(cache_path), exist_ok=True)
    unhide_file(cache_path)
    with open(cache_path, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2, ensure_ascii=False)
    make_file_hidden(cache_path)


def priority_score(source_label: str, filename: str) -> int:
    """Prefer canonical monthly L313999/L36427 files over FY-end copies or zip duplicates."""
    low = filename.lower()
    score = 0
    if source_label.startswith("Summary/"):
        score += 50
    elif source_label == "statements.zip":
        score += 30
    if "l313999" in low or "l36427" in low:
        score += 20
    if "julius_baer_portfolio_report" in low or "fy20-21" in low or "fy 21-22" in low or "julius_baer_l313999" in low:
        score -= 10  # Prefer regular monthly statement over annual PDF if both exist
    return score


def write_dict_csv(path: str, rows: List[Dict[str, Any]]) -> str:
    os.makedirs(os.path.dirname(path), exist_ok=True)
    if not rows:
        with open(path, "w", newline="", encoding="utf-8-sig") as f:
            f.write("")
        return path
    cols = list(rows[0].keys())
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=cols)
        w.writeheader()
        for r in rows:
            w.writerow({k: ("" if r.get(k) is None else r.get(k)) for k in cols})
    return path


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Consolidate multi-year Julius Baer & True North statements and sync to Google Sheets."
    )
    parser.add_argument(
        "--gsheet-id",
        default=DEFAULT_MULTIYEAR_SHEET_ID,
        help="Target Google Sheet ID to update in-place",
    )
    parser.add_argument(
        "--no-gsheets",
        action="store_true",
        help="Skip uploading workbook to Google Sheets",
    )
    parser.add_argument(
        "--export-xlsx",
        action="store_true",
        help="Also keep a local .xlsx copy under Extracted Data/all_years",
    )
    parser.add_argument(
        "--stage-xlsx",
        default=None,
        help="Optional explicit staging path for generated .xlsx before Google Sheets upload",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    setup_logging()
    logger = logging.getLogger("jb_extract.all_years")
    os.makedirs(CACHE_DIR, exist_ok=True)
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    candidates = collect_candidate_pdfs()
    logger.info("=" * 75)
    logger.info(f"MULTI-YEAR JULIUS BAER EXTRACTION (2019–2026): {len(candidates)} candidate PDFs")
    logger.info("=" * 75)

    base_pwds = ["aawph5469A", "AAWPH5469A", "aaups6375C", "AAUPS6375C"]
    # Add any folder passwords discovered
    for sub in ("2020", "2021", "2022", "2023", "2024", "2025", "2026"):
        for p in discover_folder_passwords(os.path.join(SUMMARY_ROOT, sub)):
            if p not in base_pwds:
                base_pwds.append(p)

    best_by_key: Dict[Tuple[str, str], Tuple[int, str, Dict[str, Any]]] = {}
    revised_2025_03: Optional[Dict[str, Any]] = None
    cache_hits = 0
    parsed_new = 0

    for idx, (src_lbl, pdf_path) in enumerate(candidates, start=1):
        fname = os.path.basename(pdf_path)
        cpath = get_cache_path(src_lbl, fname)
        parsed = load_cache(cpath, pdf_path)
        if parsed is not None:
            cache_hits += 1
            logger.info(f"[{idx}/{len(candidates)}] [CACHE HIT] {src_lbl}/{fname} -> {parsed['meta'].get('statement_month')}")
        else:
            logger.info(f"[{idx}/{len(candidates)}] [EXTRACTING] {src_lbl}/{fname}...")
            try:
                pdf_obj, is_enc, used_pwd = open_decrypted_pdf(pdf_path, base_pwds)
                try:
                    parsed = parse_statement_pdf(
                        pdf_obj=pdf_obj,
                        pdf_path=pdf_path,
                        is_encrypted=is_enc,
                        password=used_pwd,
                        parser_version=MULTIYEAR_PARSER_VERSION,
                    )
                finally:
                    pdf_obj.close()
                parsed["meta"]["source_folder"] = src_lbl
                save_cache(cpath, parsed)
                parsed_new += 1
                m = parsed["meta"]
                logger.info(
                    f"  -> {m.get('client_name')} | {m.get('statement_month')} | "
                    f"MainH={len(parsed['holdings_main'])}, PMSH={len(parsed['holdings_pms'])}, Val={m.get('validation_status')}"
                )
            except Exception as e:
                logger.error(f"  [ERROR] Failed '{fname}': {e}")
                continue

        m = parsed["meta"]
        sm = m.get("statement_month") or ""
        cl = "P.K.Sridharan" if "Sridharan" in (m.get("client_name") or "") and "P.K" in (m.get("client_name") or "") else "Hema Sridharan"
        if not sm:
            logger.warning(f"  [SKIP] No statement month detected for {fname}")
            continue

        dedup_key = (cl, sm)
        if sm == "2025-03" and "20250425" in fname:
            revised_2025_03 = parsed
        sc = priority_score(src_lbl, fname)
        if dedup_key not in best_by_key or sc > best_by_key[dedup_key][0]:
            best_by_key[dedup_key] = (sc, src_lbl, parsed)

    # Reconcile 2025-03 preliminary monthly PDF (20250411) with revised FY-end valuations (20250425)
    # Keeps 20250411's March-only transactions, bank ledger, realised G&L, and PMS tables intact
    # while adopting final 31-Mar-2025 Executive Summary & Main Holdings from 20250425.
    if ("Hema Sridharan", "2025-03") in best_by_key and revised_2025_03 is not None:
        sc, src_lbl, mar25 = best_by_key[("Hema Sridharan", "2025-03")]
        for k in (
            "executive_summary_asset_class",
            "executive_summary_breakup_portfolio",
            "executive_summary_aum_by_account",
            "holdings_main",
        ):
            if revised_2025_03.get(k):
                mar25[k] = revised_2025_03[k]
        mar25["meta"]["file_name"] = f"{mar25['meta'].get('file_name', '')} + 20250425 (revised 31-Mar val)"
        logger.info("Reconciled 2025-03 valuations & holdings with revised 20250425 FY report")

    # Sort chronologically (client, statement_month)
    unique_statements = [v[2] for _, v in sorted(best_by_key.items(), key=lambda kv: (kv[0][1], kv[0][0]))]

    # Inject Client Name into every asset-class summary row for clarity
    for st in unique_statements:
        cl = st["meta"].get("client_name", "")
        for r in st.get("executive_summary_asset_class", []):
            r["Client Name"] = cl

    # Save hidden summary CSV in .cache_all_years
    sum_csv_path = os.path.join(CACHE_DIR, ".DO_NOT_USE_julius_baer_all_years_summary.csv")
    sum_rows = []
    for st in unique_statements:
        m = st["meta"]
        ac_rows = st.get("executive_summary_asset_class", [])
        port = next((r for r in ac_rows if r.get("Asset Class") == "Portfolio"), {})
        pms_rows = st.get("pms_executive_summary", [])
        pms_mv = pms_rows[0].get("Closing Market Value") if pms_rows else None
        main_mv = port.get("Market Value")
        sum_rows.append({
            "Statement Month": m.get("statement_month", ""),
            "Client Name": m.get("client_name", ""),
            "As On Date": m.get("as_on_date", ""),
            "Source Folder": m.get("source_folder", ""),
            "File Name": m.get("file_name", ""),
            "Format": m.get("format_generation", "modern"),
            "Main Market Value": f"{main_mv:.2f}" if main_mv is not None else "",
            "PMS Market Value": f"{pms_mv:.2f}" if pms_mv is not None else "",
            "Holdings Count": len(st.get("holdings_main", [])),
            "Transactions Count": len(st.get("transactions_main", [])),
            "Bank Entries Count": len(st.get("bank_transactions_main", [])),
            "PMS Holdings Count": len(st.get("holdings_pms", [])),
            "Validation Status": m.get("validation_status", ""),
        })
    unhide_file(sum_csv_path)
    write_dict_csv(sum_csv_path, sum_rows)
    make_file_hidden(sum_csv_path)

    # Export all 13 normalized monthly CSVs
    csv_dir = os.path.join(OUTPUT_DIR, "csv")
    export_all_csvs(unique_statements, csv_dir)

    # Read & export FY20-21..FY24-25 Annual Excel ledgers + True North Folio 241 SOA
    fy_txns = read_fy_transactions(SUMMARY_ROOT)
    fy_rgl = read_fy_realised_gl(SUMMARY_ROOT)
    fy2425_extra = read_fy24_25_bank_and_income(SUMMARY_ROOT)
    tn_data = read_truenorth_soa(DATA_ROOT)
    tn_txns = tn_data.get("transactions", [])
    tn_summary = tn_data.get("summary", [])

    write_dict_csv(os.path.join(csv_dir, "fy_all_transactions_fy20_25.csv"), fy_txns)
    write_dict_csv(os.path.join(csv_dir, "fy_realised_gl_fy20_25.csv"), fy_rgl)
    write_dict_csv(os.path.join(csv_dir, "fy24_25_bank_book.csv"), fy2425_extra["bank_book"])
    write_dict_csv(os.path.join(csv_dir, "fy24_25_income_statement.csv"), fy2425_extra["income_statement"])
    write_dict_csv(os.path.join(csv_dir, "monthly_statement_index.csv"), sum_rows)
    if tn_txns:
        write_dict_csv(os.path.join(csv_dir, "true_north_241_transactions.csv"), tn_txns)
    if tn_summary:
        write_dict_csv(os.path.join(csv_dir, "true_north_241_summary.csv"), tn_summary)

    # Build Master Multi-Year Excel Workbook
    wb = openpyxl.Workbook()
    default_ws = wb.active

    # 1. Monthly Timeline (Asset Class == Portfolio)
    timeline_rows = []
    for st in unique_statements:
        m = st["meta"]
        by_ac = {r["Asset Class"]: r for r in st.get("executive_summary_asset_class", [])}
        port = by_ac.get("Portfolio", {})
        eq = by_ac.get("Equity", {})
        fi = by_ac.get("Fixed Income", {})
        ca = by_ac.get("Cash & Cash Equivalents", {})
        alt = by_ac.get("Alternative Investments", {})
        nr_tot = next((r for r in st.get("executive_summary_net_receipts", []) if r.get("Category") == "Total"), {})
        pms_es = st.get("pms_executive_summary", [])
        pms = pms_es[0] if pms_es else {}
        cost = port.get("Holding Cost")
        mv = port.get("Market Value")
        timeline_rows.append({
            "Statement Month": m.get("statement_month"),
            "Client Name": m.get("client_name"),
            "As On Date": m.get("as_on_date"),
            "Main Portfolio Cost": cost,
            "Main Portfolio Value": mv,
            "Main Unrealized G/L": (mv - cost) if (mv is not None and cost is not None) else None,
            "Main XIRR FYTD %": port.get("XIRR FYTD %"),
            "Main XIRR 1Y %": port.get("XIRR 1 Year %"),
            "Main XIRR 3Y %": port.get("XIRR 3 Year %"),
            "Equity %": eq.get("Portfolio %"),
            "Fixed Income %": fi.get("Portfolio %"),
            "Cash %": ca.get("Portfolio %"),
            "Alt Inv %": alt.get("Portfolio %"),
            "Monthly Net Receipts": nr_tot.get("Month Amount"),
            "FYTD Net Receipts": nr_tot.get("FYTD"),
            "PMS Closing MV": pms.get("Closing Market Value"),
            "PMS Return %": pms.get("Portfolio Return %"),
            "BSE 500 TRI %": pms.get("Benchmark Return %"),
            "Validation": m.get("validation_status"),
        })

    _write_table_sheet(
        wb,
        "Multi-Year Monthly Trend",
        "Julius Baer Portfolio — Complete Multi-Year Timeline (2019–2026)",
        f"{len(unique_statements)} unique monthly statements extracted across 2019-12 to 2026-11",
        timeline_rows,
        total_match_keys=(),
    )

    sheet_specs = [
        ("executive_summary_asset_class", "Exec - Asset Class", "Monthly Asset Class Summary, XIRR & Net Corpus"),
        ("executive_summary_net_receipts", "Exec - Net Receipts", "Monthly Net Receipts (Dividends, Interest, Other)"),
        ("holdings_main", "Main - Holdings", "Main Portfolio Monthly Holdings (2019–2026)"),
        ("transactions_main", "Main - Transactions", "Main Portfolio Monthly Investment Transactions"),
        ("bank_transactions_main", "Main - Bank Ledger", "Main Portfolio HDFC POA Bank Ledger"),
        ("realised_gain_loss_main", "Main - Realised G&L", "Main Portfolio Monthly Realised Gain & Loss"),
        ("pms_executive_summary", "PMS - Exec Summary", "PMS Performance Bridge (2023–2026)"),
        ("holdings_pms", "PMS - Holdings", "PMS Monthly Holdings"),
        ("transactions_pms", "PMS - Transactions", "PMS Monthly Equity Transactions"),
        ("bank_transactions_pms", "PMS - Bank Ledger", "PMS Axis Bank Ledger"),
        ("realised_gain_loss_pms", "PMS - Realised G&L", "PMS Monthly Realised Gain & Loss"),
    ]
    for ds_key, tab, title in sheet_specs:
        comb = []
        for st in unique_statements:
            comb.extend(st.get(ds_key, []))
        _write_table_sheet(wb, tab, title, f"Consolidated across {len(unique_statements)} monthly statements", comb)

    _write_table_sheet(wb, "FY20-25 All Txns (Excel)", "Annual FY20-21 to FY24-25 All Transactions", "Source: JB_All_Transactions_in_FY.xlsx (5 fiscal years)", fy_txns, total_match_keys=())
    _write_table_sheet(wb, "FY20-25 Realised GL (Excel)", "Annual FY20-21 to FY24-25 Realised Gain & Loss", "Source: JB_Realised_GL_Details_in_FY.xlsx (5 fiscal years)", fy_rgl, total_match_keys=())
    _write_table_sheet(wb, "FY24-25 Bank & Income", "FY24-25 Annual Bank Book", "Source: 2024.04.01-2025.03.31_JB_Bank-Book.xlsx", fy2425_extra["bank_book"], total_match_keys=())
    _write_table_sheet(wb, "Statement Audit Index", "Extracted Monthly Statement Audit Index", "Source inventory and validation status", sum_rows, total_match_keys=())
    if tn_txns:
        s0 = tn_summary[0] if tn_summary else {}
        tn_sub = (
            f"As on {s0.get('As On Date', '')} | Cash Drawn: INR {s0.get('Cash Capital Drawn (INR)', 0):,.2f} | "
            f"Principal Repaid: INR {s0.get('Cash Return of Capital / Principal Repaid (INR)', 0):,.2f} | "
            f"Closing Balance: INR {s0.get('Net Unamortized Principal Closing (INR)', 0):,.2f}"
        )
        _write_table_sheet(
            wb,
            "True North (Folio 241)",
            "True North Credit Opportunities Fund I — Folio 241 Statement of Account",
            tn_sub,
            tn_txns,
            total_match_keys=(),
        )

    wb.remove(default_ws)
    out_xlsx: Optional[str] = None
    tmp_stage: Optional[str] = None
    if args.export_xlsx:
        out_xlsx = os.path.join(OUTPUT_DIR, "Julius_Baer_All_Years_2020_2026.xlsx")
        wb.save(out_xlsx)
        stage_path = out_xlsx
    elif args.stage_xlsx:
        os.makedirs(os.path.dirname(os.path.abspath(args.stage_xlsx)), exist_ok=True)
        wb.save(args.stage_xlsx)
        stage_path = args.stage_xlsx
    else:
        fd, tmp_stage = tempfile.mkstemp(prefix="jb_all_years_", suffix=".xlsx")
        os.close(fd)
        wb.save(tmp_stage)
        stage_path = tmp_stage

    gsync_ok: Optional[bool] = None
    if not args.no_gsheets and args.gsheet_id:
        gsync_ok = sync_workbook_to_gsheet(stage_path, args.gsheet_id)

    if tmp_stage and os.path.isfile(tmp_stage) and (gsync_ok is not False):
        os.remove(tmp_stage)

    logger.info("-" * 75)
    logger.info(f"Unique monthly statements: {len(unique_statements)} (parsed new={parsed_new}, cached={cache_hits})")
    logger.info(f"FY20-25 Excel txns: {len(fy_txns)}, FY20-25 Realised GL rows: {len(fy_rgl)}, True North rows: {len(tn_txns)}")
    if out_xlsx:
        logger.info(f"Local Workbook : {out_xlsx}")
    elif args.stage_xlsx:
        logger.info(f"Staged Workbook: {args.stage_xlsx}")
    if gsync_ok is True:
        logger.info(f"Google Sheet   : https://docs.google.com/spreadsheets/d/{args.gsheet_id}/edit")
    elif gsync_ok is False:
        logger.warning(f"Google Sheet sync failed; staged workbook kept at {stage_path}")
    logger.info(f"CSVs Directory : {csv_dir}")
    logger.info("=" * 75)
    return 0 if gsync_ok is not False else 1


if __name__ == "__main__":
    sys.exit(main())
