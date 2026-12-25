"""
Google Sheets Sync Helper
Uploads/updates an openpyxl workbook directly into a Google Sheet in-place
via the `gdrive` plugin CLI (preserving spreadsheet ID, URL, and permissions).
"""

import logging
import subprocess

logger = logging.getLogger("jb_extract.gsheets_sync")

DEFAULT_MULTIYEAR_SHEET_ID = "1mlfovbbMjPlQ6d4Sz10g7OflOsxhfVoJEg7bmAOG7OE"


def sync_workbook_to_gsheet(xlsx_path: str, spreadsheet_id: str) -> bool:
    """Update an existing Google Sheet in-place from a local .xlsx staging file."""
    cmd = ["gdrive", "mutate", "update", spreadsheet_id, xlsx_path]
    logger.info("Syncing workbook to Google Sheet %s...", spreadsheet_id)
    proc = subprocess.run(cmd, capture_output=True, text=True)
    if proc.returncode != 0:
        logger.error("Google Sheets sync failed (rc=%d): %s %s", proc.returncode, proc.stdout.strip(), proc.stderr.strip())
        return False
    logger.info("Google Sheet synced: https://docs.google.com/spreadsheets/d/%s/edit (%s)", spreadsheet_id, proc.stdout.strip())
    return True
