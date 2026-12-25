"""
FY Excel Statements Reader
Reads the annual FY20-21 through FY24-25 Julius Baer Excel reports
(Transactions, Realised Gain/Loss, Bank Book, Income Statement, and FY20-25 Summary)
into normalized flat record lists.
"""

import os
import logging
from datetime import datetime
from typing import Any, Dict, List
import openpyxl

logger = logging.getLogger("jb_extract.fy_excel")


def _fmt_date(val: Any) -> str:
    if isinstance(val, datetime):
        return val.strftime("%Y-%m-%d")
    s = str(val or "").strip()
    for fmt in ("%d-%b-%Y", "%d/%m/%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(s, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return s


def _to_float(val: Any) -> Any:
    if val is None or val == "" or str(val).strip() in ("-", "--"):
        return None
    if isinstance(val, (int, float)):
        return float(val)
    try:
        return float(str(val).replace(",", "").strip())
    except ValueError:
        return None


def read_fy_transactions(summary_root: str) -> List[Dict[str, Any]]:
    """Read FY20-21 .. FY24-25 JB_All_Transactions_in_FY.xlsx files."""
    out: List[Dict[str, Any]] = []
    for yr_dir, fy_lbl in [
        ("2021", "FY20-21"),
        ("2022", "FY21-22"),
        ("2023", "FY22-23"),
        ("2024", "FY23-24"),
        ("2025", "FY24-25"),
    ]:
        d = os.path.join(summary_root, yr_dir)
        if not os.path.isdir(d):
            continue
        matches = [f for f in os.listdir(d) if "all_transactions_in_fy" in f.lower() and f.endswith(".xlsx") and not f.startswith("~")]
        if not matches:
            continue
        fp = os.path.join(d, matches[0])
        wb = openpyxl.load_workbook(fp, read_only=True, data_only=True)
        ws = wb.active
        headers = None
        for row in ws.iter_rows(values_only=True):
            if not any(row):
                continue
            vals = [str(c).strip() if c is not None else "" for c in row]
            if vals[0] == "Name" and "Instrument Name" in vals:
                headers = vals
                continue
            if headers is None:
                continue
            if not vals[0] or "Total" in vals[0] or len(vals) < 5 or not vals[2] or not row[4]:
                continue
            rec = {
                "FY": fy_lbl,
                "Client Name": vals[0],
                "Asset Class": vals[1] if len(vals) > 1 else "",
                "Product Class": vals[2] if len(vals) > 2 else "",
                "Instrument Name": vals[3] if len(vals) > 3 else "",
                "Transaction Date": _fmt_date(row[4]) if len(row) > 4 else "",
                "Folio / ISIN": vals[5] if len(vals) > 5 else "",
                "Type": vals[6] if len(vals) > 6 else "",
                "Quantity": _to_float(row[7]) if len(row) > 7 else None,
                "Rate": _to_float(row[8]) if len(row) > 8 else None,
                "Amount": _to_float(row[9]) if len(row) > 9 else None,
                "Source File": matches[0],
            }
            out.append(rec)
        wb.close()
    return out


def read_fy_realised_gl(summary_root: str) -> List[Dict[str, Any]]:
    """Read FY20-21 .. FY24-25 JB_Realised_GL_Details_in_FY.xlsx files."""
    out: List[Dict[str, Any]] = []
    for yr_dir, fy_lbl in [
        ("2021", "FY20-21"),
        ("2022", "FY21-22"),
        ("2023", "FY22-23"),
        ("2024", "FY23-24"),
        ("2025", "FY24-25"),
    ]:
        d = os.path.join(summary_root, yr_dir)
        if not os.path.isdir(d):
            continue
        matches = [f for f in os.listdir(d) if "realised_gl_details" in f.lower() and f.endswith(".xlsx") and not f.startswith("~")]
        if not matches:
            continue
        fp = os.path.join(d, matches[0])
        wb = openpyxl.load_workbook(fp, read_only=True, data_only=True)
        ws = wb.active
        headers = None
        for row in ws.iter_rows(values_only=True):
            if not any(row):
                continue
            vals = [str(c).strip() if c is not None else "" for c in row]
            if vals[0] == "Name" and ("Security / Description" in vals or "Security" in vals[2]):
                headers = vals
                continue
            if headers is None:
                continue
            if not vals[0] or "Total" in vals[0] or len(vals) < 5 or not vals[2] or not row[4]:
                continue
            rec = {
                "FY": fy_lbl,
                "Client Name": vals[0],
                "Product Class": vals[1] if len(vals) > 1 else "",
                "Security": vals[2] if len(vals) > 2 else "",
                "Purchase Date": _fmt_date(row[3]) if len(row) > 3 else "",
                "Sell Date": _fmt_date(row[4]) if len(row) > 4 else "",
                "Quantity": _to_float(row[5]) if len(row) > 5 else None,
                "Purchase Rate": _to_float(row[6]) if len(row) > 6 else None,
                "Sell Rate": _to_float(row[7]) if len(row) > 7 else None,
                "Total Acquisition Cost": _to_float(row[8]) if len(row) > 8 else None,
                "Total Sale Value": _to_float(row[9]) if len(row) > 9 else None,
                "Long Term Gain/Loss": _to_float(row[10]) if len(row) > 10 else None,
                "Short Term Gain/Loss": _to_float(row[11]) if len(row) > 11 else None,
                "Source File": matches[0],
            }
            out.append(rec)
        wb.close()
    return out


def read_fy24_25_bank_and_income(summary_root: str) -> Dict[str, List[Dict[str, Any]]]:
    """Read FY24-25 Bank Book & Income Statement Excel files if present."""
    bank_out: List[Dict[str, Any]] = []
    inc_out: List[Dict[str, Any]] = []
    d25 = os.path.join(summary_root, "2025")

    bb_path = os.path.join(d25, "2024.04.01-2025.03.31_JB_Bank-Book.xlsx")
    if os.path.isfile(bb_path):
        wb = openpyxl.load_workbook(bb_path, read_only=True, data_only=True)
        ws = wb.active
        in_data = False
        for row in ws.iter_rows(values_only=True):
            if not any(row):
                continue
            if str(row[0] or "").strip() == "Name":
                in_data = True
                continue
            if in_data and row[0] and row[1] and "Total" not in str(row[0]):
                rec_amt = _to_float(row[4])
                pay_amt = _to_float(row[5]) if len(row) > 5 else None
                if pay_amt is not None and pay_amt > 0:
                    pay_amt = -pay_amt
                net_amt = (rec_amt or 0.0) + (pay_amt or 0.0)
                bank_out.append({
                    "FY": "FY24-25",
                    "Client Name": str(row[0]).strip(),
                    "Date": _fmt_date(row[1]),
                    "Activity / Particulars": str(row[2] or "").strip(),
                    "Chq./Ref. No.": str(row[3] or "").strip(),
                    "Receipt": rec_amt,
                    "Payment": pay_amt,
                    "Amount": net_amt,
                    "Narration": str(row[6] or "").strip() if len(row) > 6 else "",
                })
        wb.close()

    inc_path = os.path.join(d25, "2024.04.01-2025.03.31_JB_Income-Statement.xlsx")
    if os.path.isfile(inc_path):
        wb = openpyxl.load_workbook(inc_path, read_only=True, data_only=True)
        ws = wb.active
        in_data = False
        for row in ws.iter_rows(values_only=True):
            if not any(row):
                continue
            if str(row[0] or "").strip() == "Name":
                in_data = True
                continue
            if in_data and row[0] and row[2] and row[3] and "Total" not in str(row[0]):
                inc_out.append({
                    "FY": "FY24-25",
                    "Client Name": str(row[0]).strip(),
                    "Income Type": str(row[1] or "").strip(),
                    "Instrument Name": str(row[2] or "").strip(),
                    "Date": _fmt_date(row[3]),
                    "Folio / ISIN": str(row[4] or "").strip(),
                    "Amount": _to_float(row[5]),
                })
        wb.close()

    return {"bank_book": bank_out, "income_statement": inc_out}
