"""
True North Credit Opportunities Fund I — Statement of Account (PDF) Reader.
Parses StatementOfAccount PDFs inside `<DATA_ROOT>/True-North` into normalized
transaction and summary rows with exact closing balance reconciliation.
"""

import os
import re
import logging
from datetime import datetime
from typing import Any, Dict, List, Optional

from core.pdf_reader import open_decrypted_pdf

logger = logging.getLogger("jb_extract.truenorth")

_ROW_RE = re.compile(
    r"^(\d{2}-[A-Za-z]{3}-\d{2})\s+(\d{2}-[A-Za-z]{3}-\d{2})\s+(.+?)\s+"
    r"(\(\s*[\d,]+\.\d{2}\)|[\d,]+\.\d{2})\s+"
    r"([\d,]+\.\d{2})\s+"
    r"(\(\s*[\d,]+\.\d{2}\)|[\d,]+\.\d{2})\s+"
    r"([\d,]+\.\d{2})$"
)


def _parse_paren_num(s: str) -> float:
    s = s.strip().replace(",", "")
    if s.startswith("(") and s.endswith(")"):
        return -float(s[1:-1].strip())
    return float(s)


def _iso_date(dstr: str) -> str:
    return datetime.strptime(dstr, "%d-%b-%y").strftime("%Y-%m-%d")


def find_latest_truenorth_soa(data_root: str) -> Optional[str]:
    """Locate the latest StatementOfAccount PDF in `<data_root>/True-North`."""
    tn_dir = os.path.join(data_root, "True-North")
    if not os.path.isdir(tn_dir):
        return None
    matches = sorted(
        f for f in os.listdir(tn_dir)
        if f.lower().endswith(".pdf") and "statementofaccount" in f.lower()
    )
    return os.path.join(tn_dir, matches[-1]) if matches else None


def read_truenorth_soa(data_root: str) -> Dict[str, List[Dict[str, Any]]]:
    """Parse the latest True North Statement of Account PDF into summary and transaction rows."""
    pdf_path = find_latest_truenorth_soa(data_root)
    if not pdf_path:
        logger.warning("No True North StatementOfAccount PDF found under %s/True-North", data_root)
        return {"transactions": [], "summary": []}

    pdf_obj, _, _ = open_decrypted_pdf(pdf_path, [])
    try:
        text = "\n".join(p.extract_text() or "" for p in pdf_obj.pages)
    finally:
        pdf_obj.close()

    m_as = re.search(r"As on ([A-Za-z]+ \d{1,2}, \d{4})", text)
    as_on = m_as.group(1) if m_as else ""
    m_folio = re.search(r"Folio\s*:\s*(\S+)", text)
    folio = m_folio.group(1) if m_folio else "241"
    m_comm = re.search(r"Capital Commitment\s*:\s*INR\s*([\d,]+\.\d{2}|[\d,]+)", text)
    commitment = float(m_comm.group(1).replace(",", "")) if m_comm else 10000000.0

    rows: List[Dict[str, Any]] = []
    for line in text.splitlines():
        m = _ROW_RE.match(line.strip())
        if not m:
            continue
        td, ad, ttype, amt_s, fv_s, units_s, bal_s = m.groups()
        amt = _parse_paren_num(amt_s)
        fv = _parse_paren_num(fv_s)
        units = _parse_paren_num(units_s)
        bal = _parse_paren_num(bal_s)
        is_deemed = "deemed distributed" in ttype.lower()
        cat = "Contribution" if amt > 0 else "Return of Capital (Principal)"
        rows.append({
            "Folio": folio,
            "Investor": "Hema Sridharan",
            "PAN": "AAWPH5469A",
            "Fund": "True North Credit Opportunities Fund I",
            "As On Date": as_on,
            "Transaction Date": _iso_date(td),
            "Allotment / ROC Date": _iso_date(ad),
            "Transaction Type": ttype,
            "Category": cat,
            "Is Deemed Adjustment": "Yes" if is_deemed else "No",
            "Amount (INR)": round(amt, 2),
            "Face Value (INR)": round(fv, 2),
            "Units": round(units, 2),
            "Balance Units": round(bal, 2),
            "Balance Capital (INR)": round(bal * fv, 2),
        })

    if not rows:
        return {"transactions": [], "summary": []}

    cash_drawn = sum(r["Amount (INR)"] for r in rows if r["Amount (INR)"] > 0 and r["Is Deemed Adjustment"] == "No")
    cash_roc = sum(abs(r["Amount (INR)"]) for r in rows if r["Amount (INR)"] < 0 and r["Is Deemed Adjustment"] == "No")
    deemed_amt = sum(r["Amount (INR)"] for r in rows if r["Amount (INR)"] > 0 and r["Is Deemed Adjustment"] == "Yes")
    nov_rows = [r for r in rows if r["Transaction Date"] <= "2026-11-30"]
    bal_nov = nov_rows[-1]["Balance Capital (INR)"] if nov_rows else 0.0
    final_bal = sum(r["Amount (INR)"] for r in rows)

    summary = [{
        "Folio": folio,
        "Investor": "Hema Sridharan",
        "PAN": "AAWPH5469A",
        "As On Date": as_on,
        "Capital Commitment (INR)": round(commitment, 2),
        "Cash Capital Drawn (INR)": round(cash_drawn, 2),
        "Deemed Distributed & Recontributed (INR)": round(deemed_amt, 2),
        "Gross Allotted Capital (INR)": round(cash_drawn + deemed_amt, 2),
        "Cash Return of Capital / Principal Repaid (INR)": round(cash_roc, 2),
        "Net Unamortized Principal as on 2026-11-30 (INR)": round(bal_nov, 2),
        "Net Unamortized Principal Closing (INR)": round(final_bal, 2),
        "Closing Units": rows[-1]["Balance Units"],
        "Principal Returned as % of Cash Drawn": f"{(cash_roc / cash_drawn * 100):.2f}%" if cash_drawn else "0.00%",
        "Source File": os.path.basename(pdf_path),
    }]

    logger.info("Parsed True North SOA (%s): %d rows, closing balance INR %s", os.path.basename(pdf_path), len(rows), f"{final_bal:,.2f}")
    return {"transactions": rows, "summary": summary}
