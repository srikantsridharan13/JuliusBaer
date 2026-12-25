"""
Legacy Julius Baer Statement Parser (Dec 2019 – Nov 2022)
Parses all-caps format statements (`EXECUTIVE SUMMARY`, `HOLDING STATEMENT`,
`TRANSACTION STATEMENT`, `REALISED GAIN & LOSS STATEMENT`) into the exact same
normalized schema as `core/parser.py`.
"""

import os
import re
import logging
from typing import Any, Dict, List, Optional

from .parser import (
    bucket_row,
    extract_isin,
    first_nonspace_x0,
    group_chars_into_rows,
    is_footer_or_header_noise,
    join_wrapped_number_parts,
    join_wrapped_text,
    normalize_date_str,
    parse_number,
    validate_parsed_statement,
    _chars_to_text,
)

logger = logging.getLogger("jb_extract.legacy_parser")


def parse_legacy_metadata(pages: List[Any], filename: str) -> Dict[str, Any]:
    """Extract client name, accounts, statement month, and as-on date from Legacy PDFs."""
    full_head = "\n".join((pg.extract_text() or "") for pg in pages[:11])

    month_label = ""
    year_val: Optional[int] = None
    month_num: Optional[int] = None
    month_name = ""

    from datetime import datetime
    # Check P3 "PORTFOLIO SUMMARY\nMay 2020\nConfidential"
    p3_text = pages[2].extract_text() or "" if len(pages) > 2 else ""
    for line in p3_text.splitlines():
        m = re.match(r"^([A-Za-z]+)\s+(20\d{2})$", line.strip())
        if m:
            try:
                dt = datetime.strptime(f"{m.group(1)} {m.group(2)}", "%B %Y")
                year_val, month_num, month_name = dt.year, dt.month, dt.strftime("%B")
                month_label = f"{year_val:04d}-{month_num:02d}"
                break
            except ValueError:
                pass

    as_on_date = ""
    m_as = re.search(r"As\s+on\s+(\d{2}-[A-Za-z]{3}-20\d{2})", full_head, re.IGNORECASE)
    if m_as:
        as_on_date = normalize_date_str(m_as.group(1))
        if not month_label:
            try:
                dt = datetime.strptime(as_on_date, "%Y-%m-%d")
                year_val, month_num, month_name = dt.year, dt.month, dt.strftime("%B")
                month_label = f"{year_val:04d}-{month_num:02d}"
            except ValueError:
                pass

    client_name = "Hema Sridharan"
    p4_text = pages[3].extract_text() or "" if len(pages) > 3 else ""
    m_cl = re.search(r"Client Name:\s*(.+)", p4_text)
    if m_cl:
        client_name = m_cl.group(1).strip()
    else:
        # Unencrypted FY-end report (P1 is EXECUTIVE SUMMARY -> line 2 is client name)
        p1_lines = [l.strip() for l in (pages[0].extract_text() or "").splitlines() if l.strip()]
        if len(p1_lines) >= 2 and p1_lines[0] == "EXECUTIVE SUMMARY":
            client_name = p1_lines[1]

    accounts: List[str] = []
    in_acc = False
    for line in p4_text.splitlines():
        s = line.strip()
        if s.startswith("Account Name"):
            in_acc = True
            continue
        if in_acc:
            if s.startswith("CONFIDENTIAL") or s.startswith("Julius Baer"):
                break
            if s:
                accounts.append(s)

    return {
        "file_name": filename,
        "client_name": client_name,
        "accounts": accounts,
        "statement_month": month_label,
        "year": year_val,
        "month_num": month_num,
        "month_name": month_name,
        "as_on_date": as_on_date,
        "pms_strategy": "",
        "pms_account_code": "",
    }


def parse_legacy_exec_summary(pages: List[Any], meta: Dict[str, Any]) -> Dict[str, Any]:
    """Parse Legacy EXECUTIVE SUMMARY: Portfolio Summary, XIRR%, Net Corpus, Net Receipts."""
    stmt_m = meta["statement_month"]
    as_on = meta["as_on_date"]

    asset_class_rows: List[Dict[str, Any]] = []
    net_receipts_rows: List[Dict[str, Any]] = []
    cleaned_ps: Dict[str, Dict[str, Optional[float]]] = {}
    xirr_map: Dict[str, Dict[str, Optional[float]]] = {}
    corpus_map: Dict[str, Dict[str, Optional[float]]] = {}

    for pg in pages:
        txt = pg.extract_text() or ""
        lines = [l.strip() for l in txt.splitlines() if l.strip()]
        if not lines or lines[0] != "EXECUTIVE SUMMARY":
            continue

        if "PORTFOLIO SUMMARY" in txt and "PORTFOLIO PERFORMANCE" in txt:
            ps_cols = [("asset_class", 0, 165), ("holding_cost", 165, 240), ("market_value", 240, 325), ("pct_portfolio", 325, 415)]
            ps_rows = group_chars_into_rows(pg, y_min=140, y_max=305, x_min=0, x_max=415, y_tol=3.5)
            for _, r_chars in ps_rows:
                b = bucket_row(r_chars, ps_cols)
                lbl = b["asset_class"] or "Portfolio"
                hc = parse_number(b["holding_cost"])
                mv = parse_number(b["market_value"])
                pt = parse_number(b["pct_portfolio"])
                if hc is not None or mv is not None:
                    cleaned_ps[lbl] = {"holding_cost": hc, "market_value": mv, "pct_portfolio": pt}

            xp_cols = [("asset_class", 415, 585), ("xirr_3y", 585, 655), ("xirr_1y", 655, 728), ("xirr_fytd", 728, 845)]
            xp_rows = group_chars_into_rows(pg, y_min=140, y_max=305, x_min=415, x_max=845, y_tol=3.5)
            for _, r_chars in xp_rows:
                b = bucket_row(r_chars, xp_cols)
                lbl = b["asset_class"] or "Portfolio"
                xirr_map[lbl] = {
                    "xirr_3y": parse_number(b["xirr_3y"]),
                    "xirr_1y": parse_number(b["xirr_1y"]),
                    "xirr_fytd": parse_number(b["xirr_fytd"]),
                }

        if "NET CORPUS" in txt and "NET RECEIPTS" in txt:
            # Left: NET CORPUS (x < 430), Right: NET RECEIPTS (x >= 430)
            nc_cols = [("asset_class", 0, 260), ("fytd", 260, 345), ("month_amt", 345, 430)]
            nc_rows = group_chars_into_rows(pg, y_min=135, y_max=290, x_min=0, x_max=430, y_tol=3.5)
            for _, r_chars in nc_rows:
                b = bucket_row(r_chars, nc_cols)
                lbl = b["asset_class"] or "Portfolio"
                fytd_v = parse_number(b["fytd"])
                if fytd_v is not None:
                    corpus_map[lbl] = {"corpus_fytd": fytd_v}

            nr_cols = [("category", 430, 665), ("fytd", 665, 745), ("month_amt", 745, 845)]
            nr_rows = group_chars_into_rows(pg, y_min=135, y_max=290, x_min=430, x_max=845, y_tol=3.5)
            for _, r_chars in nr_rows:
                b = bucket_row(r_chars, nr_cols)
                cat = b["category"] or "Total"
                if cat == "Interest on Bonds":
                    cat = "Interest on Bonds/Fixed Deposit"
                fytd_v = parse_number(b["fytd"])
                m_v = parse_number(b["month_amt"])
                if fytd_v is not None or m_v is not None:
                    net_receipts_rows.append({
                        "Statement Month": stmt_m,
                        "As On Date": as_on,
                        "Category": cat,
                        "FYTD": fytd_v,
                        "Month Amount": m_v,
                    })

    ordered = list(dict.fromkeys(list(cleaned_ps.keys()) + list(xirr_map.keys()) + list(corpus_map.keys())))
    for ac in ordered:
        ps_d = cleaned_ps.get(ac, {})
        xp_d = xirr_map.get(ac, {})
        nc_d = corpus_map.get(ac, {})
        asset_class_rows.append({
            "Statement Month": stmt_m,
            "As On Date": as_on,
            "Asset Class": ac,
            "Holding Cost": ps_d.get("holding_cost"),
            "Market Value": ps_d.get("market_value"),
            "Portfolio %": ps_d.get("pct_portfolio"),
            "XIRR 3 Year %": xp_d.get("xirr_3y"),
            "XIRR 1 Year %": xp_d.get("xirr_1y"),
            "XIRR FYTD %": xp_d.get("xirr_fytd"),
            "Net Corpus 3 Year": None,
            "Net Corpus 1 Year": None,
            "Net Corpus FYTD": nc_d.get("corpus_fytd"),
        })

    return {"asset_class_summary": asset_class_rows, "net_receipts": net_receipts_rows}


def parse_legacy_breakup(pages: List[Any], meta: Dict[str, Any]) -> List[Dict[str, Any]]:
    """Parse Legacy BREAKUP OF PORTFOLIO (left half x < 555)."""
    cols = [("name", 0, 330), ("holding_cost", 330, 412), ("market_value", 412, 490), ("alloc_pct", 490, 555)]
    results: List[Dict[str, Any]] = []
    cur_asset = ""
    cur_cat = ""

    for pg in pages:
        txt = pg.extract_text() or ""
        if "BREAKUP OF PORTFOLIO" not in txt:
            continue
        rows = group_chars_into_rows(pg, y_min=140, y_max=555, x_min=0, x_max=555, y_tol=3.5)
        for _, r_chars in rows:
            line_txt = _chars_to_text(r_chars)
            if is_footer_or_header_noise(line_txt) or "For third party products" in line_txt:
                continue
            b = bucket_row(r_chars, cols)
            name = b["name"]
            hc = parse_number(b["holding_cost"])
            mv = parse_number(b["market_value"])
            al = parse_number(b["alloc_pct"])
            x0 = first_nonspace_x0(r_chars, 330)

            if name == "Grand Total":
                results.append({
                    "Statement Month": meta["statement_month"],
                    "As On Date": meta["as_on_date"],
                    "Asset Class": "Grand Total",
                    "Category": "Grand Total",
                    "Item": "Grand Total",
                    "Level": "Grand Total",
                    "Holding Cost": hc,
                    "Market Value": mv,
                    "Allocation %": al,
                })
                continue

            if not name and (hc is not None or mv is not None):
                # Asset class subtotal row in legacy format
                continue

            if hc is None and mv is None and al is None and name:
                if x0 is not None and x0 <= 30.0:
                    cur_asset = name
                    cur_cat = ""
                elif x0 is not None and 30.0 < x0 <= 60.0:
                    cur_cat = name
                elif results:
                    results[-1]["Item"] = join_wrapped_text([results[-1]["Item"], name])
                continue

            if x0 is not None and x0 <= 30.0:
                cur_asset = name
                cur_cat = ""
                level = "Asset Class"
            elif x0 is not None and x0 <= 60.0:
                cur_cat = name
                level = "Category"
            else:
                level = "Subcategory / Instrument"

            results.append({
                "Statement Month": meta["statement_month"],
                "As On Date": meta["as_on_date"],
                "Asset Class": cur_asset,
                "Category": cur_cat or cur_asset,
                "Item": name,
                "Level": level,
                "Holding Cost": hc,
                "Market Value": mv,
                "Allocation %": al,
            })
    return results


def parse_legacy_aum(pages: List[Any], meta: Dict[str, Any]) -> List[Dict[str, Any]]:
    """Parse Legacy BREAKUP OF AUM."""
    cols = [
        ("account", 0, 365),
        ("equity", 365, 455),
        ("fixed_income", 455, 550),
        ("cash", 550, 645),
        ("alternate", 645, 740),
        ("total", 740, 845),
    ]
    results: List[Dict[str, Any]] = []
    for pg in pages:
        txt = pg.extract_text() or ""
        if "BREAKUP OF AUM" not in txt:
            continue
        rows = group_chars_into_rows(pg, y_min=135, y_max=555, y_tol=3.5)
        for _, r_chars in rows:
            line_txt = _chars_to_text(r_chars)
            if is_footer_or_header_noise(line_txt):
                continue
            b = bucket_row(r_chars, cols)
            if not b["account"]:
                continue
            results.append({
                "Statement Month": meta["statement_month"],
                "As On Date": meta["as_on_date"],
                "Client/Account Name": b["account"],
                "Equity": parse_number(b["equity"]),
                "Fixed Income": parse_number(b["fixed_income"]),
                "Cash & Cash": parse_number(b["cash"]),
                "Alternate Investments": parse_number(b["alternate"]),
                "Total": parse_number(b["total"]),
            })
    return results


LEGACY_HOLDING_COLS = [
    ("instrument", 0, 175),
    ("quantity", 175, 255),
    ("avg_price", 255, 330),
    ("holding_cost", 330, 415),
    ("price_nav", 415, 495),
    ("market_value", 495, 585),
    ("dividend_int", 585, 665),
    ("abs_gl", 665, 738),
    ("xirr_si", 738, 782),
    ("alloc_pct", 782, 845),
]


def parse_legacy_holdings(pages: List[Any], meta: Dict[str, Any]) -> Dict[str, Any]:
    """Parse Legacy HOLDING STATEMENT pages."""
    holdings: List[Dict[str, Any]] = []
    totals: Dict[str, Dict[str, Any]] = {}
    cur_cat = ""
    cur_subcat = ""

    for pg in pages:
        txt = pg.extract_text() or ""
        lines = [l.strip() for l in txt.splitlines() if l.strip()]
        if not lines or lines[0] != "HOLDING STATEMENT":
            continue

        asset_class = ""
        for l in lines[:5]:
            if "As On Date" in l:
                asset_class = l.split("As On Date")[0].strip()
                break

        rows = group_chars_into_rows(pg, y_min=140, y_max=558, y_tol=3.2)
        last_holding_y: Optional[float] = None
        name_buf: List[str] = []

        for y_top, r_chars in rows:
            line_txt = _chars_to_text(r_chars)
            if is_footer_or_header_noise(line_txt) or "For third party products" in line_txt:
                continue

            b = bucket_row(r_chars, LEGACY_HOLDING_COLS)
            inst = b["instrument"]
            hc = parse_number(b["holding_cost"])
            mv = parse_number(b["market_value"])
            al = parse_number(b["alloc_pct"])

            # Detect "Mutual Funds: Aggressive Hybrid Fund" header (no Holding Cost or Market Value)
            full_left = _chars_to_text([c for c in r_chars if c["x0"] < 730])
            if ":" in full_left and hc is None and mv is None and al is None and not b["quantity"]:
                parts = full_left.split(":", 1)
                cur_cat = parts[0].strip()
                cur_subcat = parts[1].strip()
                name_buf.clear()
                last_holding_y = None
                continue

            # Detect Subtotal / Grand Total / Asset Class Total (including wrapped "Cash & Cash Equivalents\nTotal")
            if (inst and (
                inst == "Grand Total"
                or inst == asset_class
                or inst in ("Equity", "Fixed Income", "Cash & Cash Equivalents", "Cash & Cash", "Alternative Investments", "Total")
                or inst.endswith(" Total")
                or "Total:" in inst
                or ":" in inst
            )) or (
                not inst and (hc is not None or mv is not None) and last_holding_y is None
            ):
                if inst and (inst == "Grand Total" or "Total" in inst or inst == asset_class):
                    key = inst.replace(":", "").strip()
                    totals[key] = {"holding_cost": hc, "market_value": mv, "alloc_pct": al}
                name_buf.clear()
                last_holding_y = None
                continue
            if holdings and last_holding_y is None and inst == "Total" and (hc is not None or mv is not None):
                totals["Total"] = {"holding_cost": hc, "market_value": mv, "alloc_pct": al}
                continue

            # Check for Asset Class Total line where "Equity Total" or "Mutual Funds: Equity" appears
            if " Total" in full_left and (hc is not None or mv is not None) and not b["quantity"]:
                key = full_left.split("  ")[0].strip()
                totals[key] = {"holding_cost": hc, "market_value": mv, "alloc_pct": al}
                name_buf.clear()
                last_holding_y = None
                continue

            # Primary data line of an instrument (has Holding Cost and Market Value!)
            if hc is not None or mv is not None:
                # Special case: "Mutual Funds: Equity  1,08,52,773  1,03,55,328" subtotal line
                if ":" in inst:
                    totals[inst] = {"holding_cost": hc, "market_value": mv, "alloc_pct": al}
                    name_buf.clear()
                    last_holding_y = None
                    continue

                full_name = join_wrapped_text(name_buf + ([inst] if inst else []))
                name_buf.clear()
                holdings.append({
                    "Statement Month": meta["statement_month"],
                    "As On Date": meta["as_on_date"],
                    "Asset Class": asset_class,
                    "Category": cur_cat,
                    "Subcategory": cur_subcat or cur_cat,
                    "Instrument Name": full_name,
                    "ISIN": extract_isin(full_name),
                    "Quantity": parse_number(b["quantity"]),
                    "Avg. Price/NAV": parse_number(b["avg_price"]),
                    "Holding Cost": hc,
                    "Price/NAV": parse_number(b["price_nav"]),
                    "Market Value": mv,
                    "Dividend/Int": parse_number(b["dividend_int"]),
                    "Absolute G/L": parse_number(b["abs_gl"]),
                    "Absolute G/L %": None,
                    "XIRR (SI) %": parse_number(b["xirr_si"]),
                    "Alloc %": al,
                })
                last_holding_y = y_top
            else:
                # Continuation line below previous holding row: may contain wrapped name, Abs G/L %, or wrapped decimal/NAV
                if holdings and last_holding_y is not None and (y_top - last_holding_y) < 16.0:
                    if inst and inst != "Total":
                        holdings[-1]["Instrument Name"] = join_wrapped_text([holdings[-1]["Instrument Name"], inst])
                        holdings[-1]["ISIN"] = extract_isin(holdings[-1]["Instrument Name"])
                    if b["abs_gl"]:
                        gl_pct = parse_number(b["abs_gl"])
                        if gl_pct is not None and holdings[-1]["Absolute G/L %"] is None:
                            holdings[-1]["Absolute G/L %"] = gl_pct
                elif inst:
                    name_buf.append(inst)

    return {"holdings": holdings, "totals": totals}


LEGACY_TXN_COLS = [
    ("instrument", 0, 228),
    ("txn_date", 228, 296),
    ("folio_isin", 296, 378),
    ("txn_type", 378, 480),
    ("quantity", 480, 560),
    ("rate", 560, 650),
    ("amount", 650, 750),
    ("charges", 750, 845),
]

LEGACY_TXN_CLEAN_COLS = [
    ("instrument", 0, 195),
    ("txn_date", 195, 255),
    ("folio_isin", 255, 325),
    ("txn_type", 325, 395),
    ("quantity", 395, 465),
    ("rate", 465, 535),
    ("amount", 535, 620),
    ("clean_price", 620, 700),
    ("charges", 700, 845),
]

LEGACY_BANK_COLS = [
    ("date", 0, 103),
    ("particulars", 103, 240),
    ("cheque_no", 240, 320),
    ("deposit", 320, 430),
    ("withdrawal", 430, 530),
    ("balance", 530, 620),
    ("remarks", 620, 845),
]


def parse_legacy_transactions(pages: List[Any], meta: Dict[str, Any]) -> Dict[str, Any]:
    """Parse Legacy TRANSACTION STATEMENT (Investments & Bank)."""
    inv_txns: List[Dict[str, Any]] = []
    bank_txns: List[Dict[str, Any]] = []
    bank_summary: Dict[str, Any] = {}
    cur_bank_account = ""

    for pg in pages:
        txt = pg.extract_text() or ""
        lines = [l.strip() for l in txt.splitlines() if l.strip()]
        if not lines or lines[0] != "TRANSACTION STATEMENT":
            continue
        if "No Transactions executed" in txt:
            continue

        section = ""
        for l in lines[:5]:
            if "From " in l and " To " in l:
                section = l.split("From ")[0].strip()
                break

        if section == "Bank":
            rows = group_chars_into_rows(pg, y_min=124, y_max=558, y_tol=3.2)
            current_entry: Optional[Dict[str, Any]] = None
            for _, r_chars in rows:
                line_txt = _chars_to_text(r_chars)
                if is_footer_or_header_noise(line_txt):
                    continue
                m_ba = re.search(r"Bank Transaction For\s+(.+?)\s+as per our records", line_txt)
                if m_ba:
                    cur_bank_account = m_ba.group(1).strip()
                    continue
                b = bucket_row(r_chars, LEGACY_BANK_COLS)
                if b["date"].startswith("Grand Total") or line_txt.startswith("Grand Total"):
                    if current_entry:
                        bank_txns.append(current_entry)
                        current_entry = None
                    bank_summary = {
                        "bank_account": cur_bank_account,
                        "total_deposit": parse_number(b["deposit"]),
                        "total_withdrawal": parse_number(b["withdrawal"]),
                        "closing_balance": parse_number(b["balance"]),
                    }
                    continue
                if b["date"]:
                    if current_entry:
                        bank_txns.append(current_entry)
                    current_entry = {
                        "Statement Month": meta["statement_month"],
                        "Bank Account": cur_bank_account,
                        "Date": normalize_date_str(b["date"]),
                        "Particulars": b["particulars"],
                        "Cheque No.": b["cheque_no"],
                        "Deposit Amount": parse_number(b["deposit"]),
                        "Withdrawals Amount": parse_number(b["withdrawal"]),
                        "Balance Amount": parse_number(b["balance"]),
                        "Remarks": b["remarks"],
                    }
                elif current_entry:
                    if b["particulars"]:
                        current_entry["Particulars"] = join_wrapped_text([current_entry["Particulars"], b["particulars"]])
                    if b["remarks"]:
                        current_entry["Remarks"] = join_wrapped_text([current_entry["Remarks"], b["remarks"]])
            if current_entry:
                bank_txns.append(current_entry)
            continue

        # Investment transaction page
        has_clean = "Clean Price" in txt
        cols = LEGACY_TXN_CLEAN_COLS if has_clean else LEGACY_TXN_COLS
        rows = group_chars_into_rows(pg, y_min=126, y_max=558, y_tol=3.2)
        cur_cat = ""
        cur_subcat = ""
        last_instrument = ""
        pending_record: Optional[Dict[str, Any]] = None
        pending_y: Optional[float] = None

        for y_top, r_chars in rows:
            line_txt = _chars_to_text(r_chars)
            if is_footer_or_header_noise(line_txt):
                continue
            b = bucket_row(r_chars, cols)
            full_left = _chars_to_text([c for c in r_chars if c["x0"] < 750])
            if ":" in full_left and not b["txn_date"] and not b["amount"]:
                if pending_record:
                    inv_txns.append(pending_record)
                    pending_record = None
                parts = full_left.split(":", 1)
                cur_cat = parts[0].strip()
                cur_subcat = parts[1].strip()
                last_instrument = ""
                continue

            if b["txn_date"]:
                if pending_record:
                    inv_txns.append(pending_record)
                inst_name = b["instrument"] or last_instrument
                if b["instrument"]:
                    last_instrument = b["instrument"]
                pending_record = {
                    "Statement Month": meta["statement_month"],
                    "Asset Class": section,
                    "Category": cur_cat,
                    "Subcategory": cur_subcat or cur_cat,
                    "Instrument Name": inst_name,
                    "Transaction Date": normalize_date_str(b["txn_date"]),
                    "Folio/ISIN": b["folio_isin"],
                    "Type": b["txn_type"],
                    "Quantity": parse_number(b["quantity"]),
                    "Rate": parse_number(b["rate"]),
                    "Amount": parse_number(b["amount"]),
                    "Clean Price": parse_number(b.get("clean_price")) if has_clean else None,
                    "Stamp Duty": None,
                    "STT/Expense": parse_number(b["charges"]),
                    "TDS": None,
                }
                pending_y = y_top
            elif pending_record and pending_y is not None and (y_top - pending_y) < 14.0:
                if b["instrument"]:
                    pending_record["Instrument Name"] = join_wrapped_text([pending_record["Instrument Name"], b["instrument"]])
                    last_instrument = pending_record["Instrument Name"]
                if b["txn_type"]:
                    pending_record["Type"] = join_wrapped_text([pending_record["Type"], b["txn_type"]])

        if pending_record:
            inv_txns.append(pending_record)

    return {"transactions": inv_txns, "bank_transactions": bank_txns, "bank_summary": bank_summary}


LEGACY_RGL_COLS = [
    ("security", 0, 220),
    ("quantity", 220, 300),
    ("avg_buy", 300, 365),
    ("avg_sell", 365, 435),
    ("total_buy", 435, 520),
    ("total_sell", 520, 610),
    ("long_term", 610, 695),
    ("short_term", 695, 780),
    ("abs_pct", 780, 845),
]


def parse_legacy_rgl(pages: List[Any], meta: Dict[str, Any]) -> List[Dict[str, Any]]:
    """Parse Legacy REALISED GAIN & LOSS STATEMENT."""
    results: List[Dict[str, Any]] = []
    for pg in pages:
        txt = pg.extract_text() or ""
        lines = [l.strip() for l in txt.splitlines() if l.strip()]
        if not lines or lines[0] != "REALISED GAIN & LOSS STATEMENT":
            continue
        if "No Transactions executed" in txt:
            continue

        section = ""
        for l in lines[:5]:
            if "From " in l and " To " in l:
                section = l.split("From ")[0].strip()
                break

        rows = group_chars_into_rows(pg, y_min=138, y_max=558, y_tol=3.2)
        cur_cat = ""
        cur_subcat = ""
        pending_row: Optional[Dict[str, Any]] = None
        pending_y: Optional[float] = None

        for y_top, r_chars in rows:
            line_txt = _chars_to_text(r_chars)
            if is_footer_or_header_noise(line_txt):
                continue
            b = bucket_row(r_chars, LEGACY_RGL_COLS)
            sec = b["security"]
            full_left = _chars_to_text([c for c in r_chars if c["x0"] < 750])

            if sec and ("Total:" in sec or sec.endswith("Total")):
                if pending_row:
                    results.append(pending_row)
                    pending_row = None
                continue

            if ":" in full_left and not b["quantity"]:
                if pending_row:
                    results.append(pending_row)
                    pending_row = None
                parts = full_left.split(":", 1)
                cur_cat = parts[0].strip()
                cur_subcat = parts[1].strip()
                continue

            qty = parse_number(b["quantity"])
            if qty is not None:
                if pending_row:
                    results.append(pending_row)
                pending_row = {
                    "Statement Month": meta["statement_month"],
                    "Asset Class": section,
                    "Category": cur_cat,
                    "Subcategory": cur_subcat or cur_cat,
                    "Security": sec,
                    "Quantity": qty,
                    "Avg. Purchase Rate": parse_number(b["avg_buy"]),
                    "Avg. Sell Rate": parse_number(b["avg_sell"]),
                    "Total Purchase Amount": parse_number(b["total_buy"]),
                    "Total Sell Amount": parse_number(b["total_sell"]),
                    "Long Term Gain/Loss": parse_number(b["long_term"]),
                    "Short Term Gain/Loss": parse_number(b["short_term"]),
                    "Absolute %": parse_number(b["abs_pct"]),
                }
                pending_y = y_top
            elif pending_row and sec and pending_y is not None and (y_top - pending_y) < 14.0:
                pending_row["Security"] = join_wrapped_text([pending_row["Security"], sec])

        if pending_row:
            results.append(pending_row)
    return results


def parse_legacy_statement(
    deduped_pages: List[Any], pdf_path: str, is_encrypted: bool, password: str, parser_version: str
) -> Dict[str, Any]:
    """Parse complete Legacy (2019–Nov 2022) Julius Baer statement."""
    filename = os.path.basename(pdf_path)
    meta = parse_legacy_metadata(deduped_pages, filename)
    exec_data = parse_legacy_exec_summary(deduped_pages, meta)
    breakup = parse_legacy_breakup(deduped_pages, meta)
    aum = parse_legacy_aum(deduped_pages, meta)
    hold_res = parse_legacy_holdings(deduped_pages, meta)
    txn_res = parse_legacy_transactions(deduped_pages, meta)
    rgl = parse_legacy_rgl(deduped_pages, meta)

    parsed = {
        "meta": {
            **meta,
            "file_size": os.path.getsize(pdf_path),
            "password_protected": is_encrypted,
            "password": password if is_encrypted else "",
            "parser_version": parser_version,
            "successfully_parsed": True,
            "format_generation": "legacy_2019_2022",
        },
        "executive_summary_asset_class": exec_data["asset_class_summary"],
        "executive_summary_net_receipts": exec_data["net_receipts"],
        "executive_summary_breakup_portfolio": breakup,
        "executive_summary_aum_by_account": aum,
        "holdings_main": hold_res["holdings"],
        "transactions_main": txn_res["transactions"],
        "bank_transactions_main": txn_res["bank_transactions"],
        "realised_gain_loss_main": rgl,
        "pms_executive_summary": [],
        "holdings_pms": [],
        "transactions_pms": [],
        "bank_transactions_pms": [],
        "realised_gain_loss_pms": [],
        "_totals": {
            "main_holdings": hold_res["totals"],
            "main_bank": txn_res["bank_summary"],
            "pms_holdings": {},
            "pms_bank": {},
        },
    }

    val_status, val_issues = validate_parsed_statement(parsed)
    parsed["meta"]["validation_status"] = val_status
    parsed["meta"]["validation_issues"] = val_issues
    return parsed
