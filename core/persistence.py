"""
Persistence and Incremental Caching Module
Follows the ExpenseAnalysis hidden disk-cache pattern using `.DO_NOT_USE_*` files
with the Windows FILE_ATTRIBUTE_HIDDEN (0x02) attribute so already-parsed PDFs
are skipped on subsequent runs without re-decrypting or re-parsing.
"""

import os
import csv
import json
import logging
from typing import Any, Dict, List, Optional

logger = logging.getLogger("jb_extract.persistence")

PARSER_VERSION = "1.2"

SUMMARY_FILENAME = ".DO_NOT_USE_julius_baer_summary-details.csv"

SUMMARY_COLUMNS = [
    "Statement Month",
    "Year",
    "Month",
    "As On Date",
    "File Name",
    "File Size",
    "Password Protected",
    "Password",
    "Successfully Parsed",
    "Main Market Value",
    "PMS Market Value",
    "Total Portfolio Value",
    "Holdings Count",
    "Transactions Count",
    "Bank Entries Count",
    "PMS Holdings Count",
    "PMS Transactions Count",
    "Validation Status",
]


def make_file_hidden(filepath: str) -> None:
    """Set the Windows hidden file attribute (0x02) if supported."""
    if os.name == "nt" and os.path.exists(filepath):
        try:
            import ctypes
            ctypes.windll.kernel32.SetFileAttributesW(str(filepath), 0x02)
        except Exception:
            pass


def unhide_file(filepath: str) -> None:
    """Clear the Windows hidden attribute (0x80 = NORMAL) before modifying an existing file."""
    if os.name == "nt" and os.path.exists(filepath):
        try:
            import ctypes
            ctypes.windll.kernel32.SetFileAttributesW(str(filepath), 0x80)
        except Exception:
            pass


def get_summary_csv_path(statements_folder: str) -> str:
    """Return path to the hidden summary database CSV inside statements_folder."""
    return os.path.join(statements_folder, SUMMARY_FILENAME)


def get_statement_cache_path(statements_folder: str, pdf_filename: str) -> str:
    """Return path to the hidden per-statement JSON cache file (.DO_NOT_USE_julius_baer_<stem>.json)."""
    stem = os.path.splitext(pdf_filename)[0]
    safe_stem = "".join(c if c.isalnum() or c in ("-", "_") else "_" for c in stem)
    return os.path.join(statements_folder, f".DO_NOT_USE_julius_baer_{safe_stem}.json")


def load_cached_statement(statements_folder: str, pdf_path: str) -> Optional[Dict[str, Any]]:
    """
    Load parsed statement data from hidden `.DO_NOT_USE_*` cache if present and valid.
    Verifies file size and parser version so updated PDFs are automatically re-parsed.
    """
    pdf_filename = os.path.basename(pdf_path)
    cache_path = get_statement_cache_path(statements_folder, pdf_filename)
    if not os.path.isfile(cache_path):
        return None

    try:
        with open(cache_path, "r", encoding="utf-8") as f:
            data = json.load(f)
        meta = data.get("meta", {})
        if meta.get("parser_version") != PARSER_VERSION:
            return None
        expected_size = os.path.getsize(pdf_path)
        if meta.get("file_size") != expected_size:
            return None
        if not meta.get("successfully_parsed"):
            return None
        return data
    except Exception as e:
        logger.warning(f"Failed to read cache '{os.path.basename(cache_path)}': {e}")
        return None


def save_cached_statement(statements_folder: str, pdf_filename: str, data: Dict[str, Any]) -> str:
    """Save parsed statement data to hidden `.DO_NOT_USE_*` JSON file."""
    cache_path = get_statement_cache_path(statements_folder, pdf_filename)
    unhide_file(cache_path)
    with open(cache_path, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2, ensure_ascii=False)
    make_file_hidden(cache_path)
    return cache_path


def save_summary_csv(statements_folder: str, records: List[Dict[str, Any]]) -> str:
    """Write hidden `.DO_NOT_USE_julius_baer_summary-details.csv` sorted chronologically."""
    summary_path = get_summary_csv_path(statements_folder)
    sorted_recs = sorted(
        records,
        key=lambda r: (str(r.get("Statement Month", "")), str(r.get("File Name", ""))),
    )
    unhide_file(summary_path)
    with open(summary_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=SUMMARY_COLUMNS, extrasaction="ignore")
        writer.writeheader()
        for rec in sorted_recs:
            writer.writerow({col: rec.get(col, "") for col in SUMMARY_COLUMNS})
    make_file_hidden(summary_path)
    return summary_path
