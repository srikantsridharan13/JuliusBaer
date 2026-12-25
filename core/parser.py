"""
Coordinate-Aware Julius Baer Statement Parser
Extracts all structured datasets from both Main Portfolio and PMS sections
of Julius Baer monthly Portfolio Summary PDFs.

Uses char-level deduplication (`page.dedupe_chars(tolerance=1)`) to eliminate
overprinted-bold artifacts (e.g. Oct/Nov 2026 PDFs) and strict x-coordinate
column bucketing so adjacent columns never merge.
"""

import re
import logging
from datetime import datetime
from typing import Any, Dict, List, Optional, Tuple

logger = logging.getLogger("jb_extract.parser")

# ---------------------------------------------------------------------------
# Generic char-bucketing & numeric parsing helpers
# ---------------------------------------------------------------------------

def parse_number(val: Optional[str]) -> Optional[float]:
    """Parse Indian/standard formatted numbers including parentheses negatives."""
    if val is None:
        return None
    s = str(val).strip()
    if not s or s in ("-", "--", "—", "NA", "N/A"):
        return None
    s = s.replace("%", "").strip()
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg = True
        s = s[1:-1].strip()
    elif s.startswith("-"):
        neg = True
        s = s[1:].strip()
    s = s.replace(",", "").strip()
    if not s:
        return None
    try:
        num = float(s)
        return -num if neg else num
    except ValueError:
        return None


def _chars_to_text(chars: List[Dict[str, Any]], gap_threshold: float = 1.6) -> str:
    """Reconstruct text from a list of pdfplumber chars sorted by x0."""
    if not chars:
        return ""
    ordered = sorted(chars, key=lambda c: c["x0"])
    parts: List[str] = []
    prev_x1: Optional[float] = None
    for c in ordered:
        ch = c["text"]
        if prev_x1 is not None and ch != " " and (c["x0"] - prev_x1) > gap_threshold:
            if not parts or parts[-1] != " ":
                parts.append(" ")
        parts.append(ch)
        prev_x1 = c["x1"]
    return re.sub(r"\s+", " ", "".join(parts)).strip()


def group_chars_into_rows(
    page,
    y_min: float = 0.0,
    y_max: float = 9999.0,
    x_min: float = 0.0,
    x_max: float = 9999.0,
    y_tol: float = 3.2,
) -> List[Tuple[float, List[Dict[str, Any]]]]:
    """Group deduplicated chars on a page into horizontal y-rows."""
    chars = [
        c
        for c in page.chars
        if y_min <= c["top"] <= y_max and x_min <= c["x0"] < x_max
    ]
    chars.sort(key=lambda c: (c["top"], c["x0"]))
    rows: List[Tuple[float, List[Dict[str, Any]]]] = []
    for c in chars:
        if not rows or abs(c["top"] - rows[-1][0]) > y_tol:
            rows.append((c["top"], [c]))
        else:
            rows[-1][1].append(c)
    return rows


def bucket_row(
    row_chars: List[Dict[str, Any]],
    columns: List[Tuple[str, float, float]],
) -> Dict[str, str]:
    """Assign chars in a y-row into named column x-ranges."""
    out: Dict[str, str] = {}
    for col_name, x0, x1 in columns:
        col_chars = [c for c in row_chars if x0 <= c["x0"] < x1]
        out[col_name] = _chars_to_text(col_chars)
    return out


def first_nonspace_x0(row_chars: List[Dict[str, Any]], x_max: float = 200.0) -> Optional[float]:
    """Return the x0 of the first non-whitespace character in the left column."""
    xs = [c["x0"] for c in row_chars if c["x0"] < x_max and c["text"].strip()]
    return min(xs) if xs else None


def join_wrapped_text(parts: List[str]) -> str:
    """Join wrapped text fragments intelligently (respecting trailing hyphens)."""
    res = ""
    for p in parts:
        p = p.strip()
        if not p:
            continue
        if not res:
            res = p
        elif res.endswith("-"):
            res += p
        else:
            res += " " + p
    return res


def join_wrapped_number_parts(parts: List[str]) -> Optional[float]:
    """Join wrapped decimal fragments (e.g. '5,07,804.815' + '0' -> 507804.8150)."""
    cleaned = [p.strip() for p in parts if p.strip()]
    if not cleaned:
        return None
    if len(cleaned) == 1:
        return parse_number(cleaned[0])
    # If second part is pure digits (wrapped decimal tail), concatenate without space
    joined = cleaned[0]
    for nxt in cleaned[1:]:
        if nxt.isdigit():
            joined += nxt
        else:
            joined = nxt
    return parse_number(joined)


def normalize_date_str(s: str) -> str:
    """Convert DD-Mon-YYYY or DD/MM/YYYY to YYYY-MM-DD when possible."""
    s = (s or "").strip()
    for fmt in ("%d-%b-%Y", "%d %b %Y", "%d/%m/%Y", "%d-%m-%Y"):
        try:
            return datetime.strptime(s, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return s


def extract_isin(text: str) -> str:
    """Extract Indian ISIN code (e.g. INE121A08PG6 / INF...) if present."""
    m = re.search(r"\b(IN[EF][A-Z0-9]{9})\b", text or "")
    return m.group(1) if m else ""


def is_footer_or_header_noise(line_text: str) -> bool:
    t = line_text.strip()
    if not t:
        return True
    if re.match(r"^C3\b", t) or re.match(r"^\d+\s+of\s+\d+$", t):
        return True
    if re.match(r"^C3\s+\d+\s+of\s+\d+$", t):
        return True
    return False


# ---------------------------------------------------------------------------
# Metadata extraction (Month, As On Date, Accounts, PMS Account Code)
# ---------------------------------------------------------------------------

def parse_statement_metadata(pages: List[Any], filename: str) -> Dict[str, Any]:
    """Extract client name, accounts, statement month/year, and as-on date."""
    p3_text = pages[2].extract_text() or "" if len(pages) > 2 else ""
    p4_text = pages[3].extract_text() or "" if len(pages) > 3 else ""
    head_text = "\n".join((pg.extract_text() or "") for pg in pages[:10])

    month_label = ""
    year_val: Optional[int] = None
    month_num: Optional[int] = None
    month_name = ""

    # Page 3: "PORTFOLIO SUMMARY\nDecember 2025\nConfidential"
    for line in p3_text.splitlines():
        l = line.strip()
        m = re.match(r"^([A-Za-z]+)\s+(20\d{2})$", l)
        if m:
            try:
                dt = datetime.strptime(f"{m.group(1)} {m.group(2)}", "%B %Y")
                year_val = dt.year
                month_num = dt.month
                month_name = dt.strftime("%B")
                month_label = f"{year_val:04d}-{month_num:02d}"
                break
            except ValueError:
                pass

    # Fallback from Executive Summary "As on 31-Dec-2025"
    as_on_date = ""
    m_as = re.search(r"As\s+on\s+(\d{2}-[A-Za-z]{3}-20\d{2})", head_text, re.IGNORECASE)
    if m_as:
        as_on_date = normalize_date_str(m_as.group(1))
        if not month_label:
            try:
                dt = datetime.strptime(as_on_date, "%Y-%m-%d")
                year_val = dt.year
                month_num = dt.month
                month_name = dt.strftime("%B")
                month_label = f"{year_val:04d}-{month_num:02d}"
            except ValueError:
                pass

    client_name = "Hema Sridharan"
    m_cl = re.search(r"Client Name:\s*(.+)", p4_text)
    if m_cl:
        client_name = m_cl.group(1).strip()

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

    pms_strategy = ""
    pms_code = ""
    for pg in pages:
        txt = pg.extract_text() or ""
        if "PMS Account Code:" in txt:
            m_st = re.search(r"Strategy Name:\s*(.+)", txt)
            m_pc = re.search(r"PMS Account Code:\s*(\S+)", txt)
            if m_st:
                pms_strategy = m_st.group(1).strip()
            if m_pc:
                pms_code = m_pc.group(1).strip()
            break

    return {
        "file_name": filename,
        "client_name": client_name,
        "accounts": accounts,
        "statement_month": month_label,
        "year": year_val,
        "month_num": month_num,
        "month_name": month_name,
        "as_on_date": as_on_date,
        "pms_strategy": pms_strategy or "JULIUS BAER INDIA PREMIER OPPORTUNITIES PORTFOLIO",
        "pms_account_code": pms_code or "100120",
    }


# ---------------------------------------------------------------------------
# Main Portfolio Executive Summary Parsers
# ---------------------------------------------------------------------------

def parse_exec_summary_p6(page, meta: Dict[str, Any]) -> Dict[str, Any]:
    """Parse P6: Portfolio Summary, XIRR%, Net Receipts, and Net Corpus."""
    stmt_m = meta["statement_month"]
    as_on = meta["as_on_date"]

    # 1) Portfolio Summary (top-left: y 125..280, x < 410)
    ps_cols = [("asset_class", 0, 155), ("holding_cost", 155, 235), ("market_value", 235, 320), ("pct_portfolio", 320, 410)]
    ps_rows = group_chars_into_rows(page, y_min=125, y_max=285, x_min=0, x_max=410, y_tol=3.5)

    # 2) Portfolio Performance XIRR% (top-right: y 125..280, x >= 415)
    xp_cols = [("asset_class", 415, 595), ("xirr_3y", 595, 665), ("xirr_1y", 665, 740), ("xirr_fytd", 740, 845)]
    xp_rows = group_chars_into_rows(page, y_min=125, y_max=285, x_min=415, x_max=845, y_tol=3.5)

    # 3) Net Receipts (bottom-left: y 345..500, x < 410)
    nr_cols = [("category", 0, 175), ("fytd", 175, 305), ("month_amt", 305, 410)]
    nr_rows = group_chars_into_rows(page, y_min=345, y_max=510, x_min=0, x_max=410, y_tol=3.5)

    # 4) Net Corpus (bottom-right: y 345..500, x >= 415)
    nc_cols = [("asset_class", 415, 575), ("corpus_3y", 575, 660), ("corpus_1y", 660, 745), ("corpus_fytd", 745, 845)]
    nc_rows = group_chars_into_rows(page, y_min=345, y_max=510, x_min=415, x_max=845, y_tol=3.5)

    def _collect_left_summary(raw_rows, cols):
        items = []
        pending_label: List[str] = []
        for _, r_chars in raw_rows:
            b = bucket_row(r_chars, cols)
            lbl = b[cols[0][0]]
            nums = [parse_number(b[c[0]]) for c in cols[1:]]
            has_num = any(v is not None for v in nums)
            if has_num:
                full_lbl = join_wrapped_text(pending_label + ([lbl] if lbl else []))
                pending_label = []
                if not full_lbl:
                    full_lbl = "Total"
                items.append((full_lbl, nums))
            elif lbl:
                # Could be first line of wrapped label like "Cash & Cash"
                if items and not pending_label and "Cash & Cash" in items[-1][0] and "Equivalents" not in items[-1][0] and lbl == "Equivalents":
                    items[-1] = (items[-1][0] + " Equivalents", items[-1][1])
                else:
                    pending_label.append(lbl)
        return items

    ps_items = _collect_left_summary(ps_rows, ps_cols)
    # Fix wrapped "Cash & Cash" / "Equivalents" where numbers sit on middle y=200
    cleaned_ps: Dict[str, Dict[str, Optional[float]]] = {}
    for lbl, nums in ps_items:
        norm = "Portfolio" if lbl == "Total" else lbl
        cleaned_ps[norm] = {
            "holding_cost": nums[0],
            "market_value": nums[1],
            "pct_portfolio": nums[2],
        }

    xirr_map: Dict[str, Dict[str, Optional[float]]] = {}
    for _, r_chars in xp_rows:
        b = bucket_row(r_chars, xp_cols)
        lbl = b["asset_class"] or "Portfolio"
        xirr_map[lbl] = {
            "xirr_3y": parse_number(b["xirr_3y"]),
            "xirr_1y": parse_number(b["xirr_1y"]),
            "xirr_fytd": parse_number(b["xirr_fytd"]),
        }

    corpus_map: Dict[str, Dict[str, Optional[float]]] = {}
    for _, r_chars in nc_rows:
        b = bucket_row(r_chars, nc_cols)
        lbl = b["asset_class"] or "Portfolio"
        corpus_map[lbl] = {
            "corpus_3y": parse_number(b["corpus_3y"]),
            "corpus_1y": parse_number(b["corpus_1y"]),
            "corpus_fytd": parse_number(b["corpus_fytd"]),
        }

    asset_class_rows: List[Dict[str, Any]] = []
    ordered_classes = list(dict.fromkeys(list(cleaned_ps.keys()) + list(xirr_map.keys()) + list(corpus_map.keys())))
    for ac in ordered_classes:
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
            "Net Corpus 3 Year": nc_d.get("corpus_3y"),
            "Net Corpus 1 Year": nc_d.get("corpus_1y"),
            "Net Corpus FYTD": nc_d.get("corpus_fytd"),
        })

    net_receipts_rows: List[Dict[str, Any]] = []
    for _, r_chars in nr_rows:
        b = bucket_row(r_chars, nr_cols)
        cat = b["category"] or "Total"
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

    return {
        "asset_class_summary": asset_class_rows,
        "net_receipts": net_receipts_rows,
    }


def parse_breakup_of_portfolio(pages: List[Any], meta: Dict[str, Any]) -> List[Dict[str, Any]]:
    """Parse Executive Summary -> Breakup of Portfolio pages."""
    cols = [("name", 0, 470), ("holding_cost", 470, 585), ("market_value", 585, 710), ("alloc_pct", 710, 845)]
    results: List[Dict[str, Any]] = []
    cur_asset = ""
    cur_cat = ""

    for pg in pages:
        txt = pg.extract_text() or ""
        if not (txt.startswith("Executive Summary") and "Breakup of Portfolio" in txt):
            continue
        rows = group_chars_into_rows(pg, y_min=122, y_max=555, y_tol=3.5)
        for _, r_chars in rows:
            line_txt = _chars_to_text(r_chars)
            if is_footer_or_header_noise(line_txt) or "For third party products" in line_txt:
                continue
            b = bucket_row(r_chars, cols)
            name = b["name"]
            hc = parse_number(b["holding_cost"])
            mv = parse_number(b["market_value"])
            al = parse_number(b["alloc_pct"])
            if not name and hc is None and mv is None:
                continue

            x0 = first_nonspace_x0(r_chars, 470)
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

            if hc is None and mv is None and al is None and name:
                # Wrapped previous item name
                if results:
                    results[-1]["Item"] = join_wrapped_text([results[-1]["Item"], name])
                continue

            if x0 is not None and x0 <= 28.0:
                cur_asset = name
                cur_cat = ""
                level = "Asset Class"
            elif x0 is not None and x0 <= 33.2:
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


def parse_breakup_of_aum(pages: List[Any], meta: Dict[str, Any]) -> List[Dict[str, Any]]:
    """Parse Executive Summary -> Breakup of AUM page."""
    cols = [
        ("account", 0, 375),
        ("equity", 375, 465),
        ("fixed_income", 465, 558),
        ("cash", 558, 655),
        ("alternate", 655, 748),
        ("total", 748, 845),
    ]
    results: List[Dict[str, Any]] = []
    for pg in pages:
        txt = pg.extract_text() or ""
        if not (txt.startswith("Executive Summary") and "Breakup of AUM" in txt):
            continue
        rows = group_chars_into_rows(pg, y_min=124, y_max=555, y_tol=3.5)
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


# ---------------------------------------------------------------------------
# Main Holding Statement Parser
# ---------------------------------------------------------------------------

MAIN_HOLDING_COLS = [
    ("instrument", 0, 205),
    ("quantity", 205, 296),
    ("avg_price", 296, 368),
    ("holding_cost", 368, 445),
    ("price_nav", 445, 520),
    ("market_value", 520, 598),
    ("dividend_int", 598, 668),
    ("abs_gl", 668, 724),
    ("abs_gl_pct", 724, 768),
    ("xirr_si", 768, 803),
    ("alloc_pct", 803, 845),
]


def parse_main_holdings(pages: List[Any], meta: Dict[str, Any]) -> Dict[str, Any]:
    """Parse Main Portfolio Holding Statement pages (non-PMS)."""
    holdings: List[Dict[str, Any]] = []
    totals: Dict[str, Dict[str, Any]] = {}
    cur_category = ""
    cur_subcat = ""

    for pg in pages:
        txt = pg.extract_text() or ""
        lines = [l.strip() for l in txt.splitlines() if l.strip()]
        if not lines or lines[0] != "Holding Statement":
            continue
        if any("JULIUS BAER INDIA PREMIER" in l for l in lines[:5]):
            continue

        # Asset class is on line 3 e.g. "Equity Amount in"
        asset_class = ""
        for l in lines[:5]:
            if "Amount in" in l:
                asset_class = l.replace("Amount in", "").strip()
                break

        rows = group_chars_into_rows(pg, y_min=132, y_max=558, y_tol=3.2)

        # Accumulate wrapped lines for an instrument until Market Value / Holding Cost line arrives
        name_buf: List[str] = []
        qty_buf: List[str] = []
        avg_buf: List[str] = []
        price_buf: List[str] = []

        def _flush_buffers():
            name_buf.clear()
            qty_buf.clear()
            avg_buf.clear()
            price_buf.clear()

        for _, r_chars in rows:
            line_txt = _chars_to_text(r_chars)
            if is_footer_or_header_noise(line_txt) or "For third party products" in line_txt:
                continue

            b = bucket_row(r_chars, MAIN_HOLDING_COLS)
            inst = b["instrument"]
            x0 = first_nonspace_x0(r_chars, 205)

            hc = parse_number(b["holding_cost"])
            mv = parse_number(b["market_value"])
            al = parse_number(b["alloc_pct"])

            # Detect Grand Total / Asset Class Total / Category row
            if inst and (inst == "Grand Total" or inst.endswith(" Total")):
                _flush_buffers()
                totals[inst] = {
                    "holding_cost": hc,
                    "market_value": mv,
                    "dividend_int": parse_number(b["dividend_int"]),
                    "abs_gl": parse_number(b["abs_gl"]),
                    "abs_gl_pct": parse_number(b["abs_gl_pct"]),
                    "alloc_pct": al,
                }
                continue

            # Category header (x0 <= 28.0)
            if inst and x0 is not None and x0 <= 28.0 and b["quantity"] == "" and b["avg_price"] == "":
                _flush_buffers()
                cur_category = inst
                cur_subcat = ""
                totals[f"{asset_class}::{cur_category}"] = {
                    "holding_cost": hc,
                    "market_value": mv,
                    "alloc_pct": al,
                }
                continue

            # Subcategory header (28.0 < x0 <= 33.2)
            if inst and x0 is not None and 28.0 < x0 <= 33.2 and hc is None and mv is None:
                _flush_buffers()
                cur_subcat = _chars_to_text([c for c in r_chars if c["x0"] < 790])
                continue

            # Otherwise part of an instrument row (x0 >= 33.2 or continuation line)
            if inst:
                name_buf.append(inst)
            if b["quantity"]:
                qty_buf.append(b["quantity"])
            if b["avg_price"]:
                avg_buf.append(b["avg_price"])
            if b["price_nav"]:
                price_buf.append(b["price_nav"])

            # Terminal line of an instrument has Holding Cost or Market Value or Alloc %
            if hc is not None or mv is not None or al is not None:
                full_name = join_wrapped_text(name_buf)
                qty_val = join_wrapped_number_parts(qty_buf)
                avg_val = join_wrapped_number_parts(avg_buf)
                price_val = join_wrapped_number_parts(price_buf)
                holdings.append({
                    "Statement Month": meta["statement_month"],
                    "As On Date": meta["as_on_date"],
                    "Asset Class": asset_class,
                    "Category": cur_category,
                    "Subcategory": cur_subcat or cur_category,
                    "Instrument Name": full_name,
                    "ISIN": extract_isin(full_name),
                    "Quantity": qty_val,
                    "Avg. Price/NAV": avg_val,
                    "Holding Cost": hc,
                    "Price/NAV": price_val,
                    "Market Value": mv,
                    "Dividend/Int": parse_number(b["dividend_int"]),
                    "Absolute G/L": parse_number(b["abs_gl"]),
                    "Absolute G/L %": parse_number(b["abs_gl_pct"]),
                    "XIRR (SI) %": parse_number(b["xirr_si"]),
                    "Alloc %": al,
                })
                _flush_buffers()

    return {"holdings": holdings, "totals": totals}


# ---------------------------------------------------------------------------
# Main Transaction Statement Parser (Investments & Bank)
# ---------------------------------------------------------------------------

TXN_COLS_STANDARD = [
    ("instrument", 0, 240),
    ("txn_date", 240, 298),
    ("folio_isin", 298, 360),
    ("txn_type", 360, 445),
    ("quantity", 445, 535),
    ("rate", 535, 605),
    ("amount", 605, 685),
    ("stamp_duty", 685, 735),
    ("stt_expense", 735, 785),
    ("tds", 785, 845),
]

TXN_COLS_CLEAN_PRICE = [
    ("instrument", 0, 205),
    ("txn_date", 205, 262),
    ("folio_isin", 262, 320),
    ("txn_type", 320, 385),
    ("quantity", 385, 460),
    ("rate", 460, 525),
    ("amount", 525, 605),
    ("clean_price", 605, 690),
    ("stamp_duty", 690, 740),
    ("stt_expense", 740, 788),
    ("tds", 788, 845),
]

MAIN_BANK_COLS = [
    ("date", 0, 85),
    ("particulars", 85, 228),
    ("cheque_no", 228, 310),
    ("deposit", 310, 418),
    ("withdrawal", 418, 520),
    ("balance", 520, 608),
    ("remarks", 608, 845),
]


def parse_main_transactions(pages: List[Any], meta: Dict[str, Any]) -> Dict[str, Any]:
    """Parse Main Portfolio Investment Transactions and HDFC Bank Transactions."""
    inv_txns: List[Dict[str, Any]] = []
    bank_txns: List[Dict[str, Any]] = []
    bank_summary: Dict[str, Any] = {}
    cur_bank_account = ""

    for pg in pages:
        txt = pg.extract_text() or ""
        lines = [l.strip() for l in txt.splitlines() if l.strip()]
        if not lines or lines[0] != "Transaction Statement":
            continue
        if any("JULIUS BAER INDIA PREMIER" in l for l in lines[:5]):
            continue
        if "No Transactions executed" in txt:
            continue

        # Determine section type
        section = ""
        for l in lines[:5]:
            if "Amount in" in l:
                section = l.replace("Amount in", "").strip()
                break

        if section == "Bank":
            rows = group_chars_into_rows(pg, y_min=118, y_max=558, y_tol=3.2)
            current_entry: Optional[Dict[str, Any]] = None
            for _, r_chars in rows:
                line_txt = _chars_to_text(r_chars)
                if is_footer_or_header_noise(line_txt):
                    continue
                m_ba = re.search(r"Bank Transaction For\s+(.+?)\s+as per our records", line_txt)
                if m_ba:
                    cur_bank_account = m_ba.group(1).strip()
                    continue

                b = bucket_row(r_chars, MAIN_BANK_COLS)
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
        cols = TXN_COLS_CLEAN_PRICE if has_clean else TXN_COLS_STANDARD
        rows = group_chars_into_rows(pg, y_min=120, y_max=558, y_tol=3.2)

        cur_cat = ""
        cur_subcat = ""
        last_instrument = ""
        pending_inst: List[str] = []
        pending_type: List[str] = []
        pending_record: Optional[Dict[str, Any]] = None
        pending_y: Optional[float] = None

        def _flush_pending():
            nonlocal pending_record, pending_y
            if pending_record is not None:
                if pending_inst:
                    pending_record["Instrument Name"] = join_wrapped_text(
                        [pending_record["Instrument Name"]] + pending_inst
                    )
                    pending_inst.clear()
                if pending_type:
                    pending_record["Type"] = join_wrapped_text(
                        [pending_record["Type"]] + pending_type
                    )
                    pending_type.clear()
                inv_txns.append(pending_record)
                pending_record = None
                pending_y = None

        for y_top, r_chars in rows:
            line_txt = _chars_to_text(r_chars)
            if is_footer_or_header_noise(line_txt):
                continue
            b = bucket_row(r_chars, cols)
            x0 = first_nonspace_x0(r_chars, 200)
            has_data = any(
                b[k] for k in ("txn_date", "folio_isin", "txn_type", "quantity", "rate", "amount")
            )

            if not has_data and b["instrument"]:
                # Category/Subcategory header or wrapped instrument text
                if x0 is not None and x0 <= 28.0:
                    _flush_pending()
                    cur_cat = _chars_to_text([c for c in r_chars if c["x0"] < 790])
                    cur_subcat = ""
                    last_instrument = ""
                elif x0 is not None and 28.0 < x0 <= 33.2:
                    _flush_pending()
                    cur_subcat = _chars_to_text([c for c in r_chars if c["x0"] < 790])
                    last_instrument = ""
                else:
                    if pending_record is not None and pending_y is not None and (y_top - pending_y) < 8.5 and not pending_inst:
                        pending_record["Instrument Name"] = join_wrapped_text(
                            [pending_record["Instrument Name"], b["instrument"]]
                        )
                        last_instrument = pending_record["Instrument Name"]
                    else:
                        pending_inst.append(b["instrument"])
                continue

            if not has_data and not b["instrument"]:
                continue

            # Row has transaction data
            if b["txn_date"]:
                _flush_pending()
                inst_name = join_wrapped_text(pending_inst + ([b["instrument"]] if b["instrument"] else []))
                pending_inst.clear()
                if not inst_name:
                    inst_name = last_instrument
                else:
                    last_instrument = inst_name
                t_type = join_wrapped_text(pending_type + ([b["txn_type"]] if b["txn_type"] else []))
                if t_type == "CorpusOut":
                    t_type = "Corpus Out"
                pending_type.clear()

                pending_record = {
                    "Statement Month": meta["statement_month"],
                    "Asset Class": section,
                    "Category": cur_cat,
                    "Subcategory": cur_subcat or cur_cat,
                    "Instrument Name": inst_name,
                    "Transaction Date": normalize_date_str(b["txn_date"]),
                    "Folio/ISIN": b["folio_isin"],
                    "Type": t_type,
                    "Quantity": parse_number(b["quantity"]),
                    "Rate": parse_number(b["rate"]),
                    "Amount": parse_number(b["amount"]),
                    "Clean Price": parse_number(b.get("clean_price")) if has_clean else None,
                    "Stamp Duty": parse_number(b["stamp_duty"]),
                    "STT/Expense": parse_number(b["stt_expense"]),
                    "TDS": parse_number(b["tds"]),
                }
                pending_y = y_top
            else:
                # Continuation line (either tail of pending_record if close in y, or prefix of NEXT row)
                if pending_record is not None and pending_y is not None and (y_top - pending_y) < 8.5:
                    if b["instrument"]:
                        pending_record["Instrument Name"] = join_wrapped_text(
                            [pending_record["Instrument Name"], b["instrument"]]
                        )
                        last_instrument = pending_record["Instrument Name"]
                    if b["txn_type"]:
                        pending_record["Type"] = join_wrapped_text([pending_record["Type"], b["txn_type"]])
                else:
                    _flush_pending()
                    if b["instrument"]:
                        pending_inst.append(b["instrument"])
                    if b["txn_type"]:
                        pending_type.append(b["txn_type"])

        _flush_pending()

    return {
        "transactions": inv_txns,
        "bank_transactions": bank_txns,
        "bank_summary": bank_summary,
    }


# ---------------------------------------------------------------------------
# Main Realised Gain & Loss Parser
# ---------------------------------------------------------------------------

MAIN_RGL_COLS = [
    ("security", 0, 248),
    ("quantity", 248, 310),
    ("avg_buy", 310, 378),
    ("avg_sell", 378, 448),
    ("total_buy", 448, 532),
    ("total_sell", 532, 615),
    ("long_term", 615, 695),
    ("short_term", 695, 770),
    ("abs_pct", 770, 845),
]


def parse_main_rgl(pages: List[Any], meta: Dict[str, Any]) -> List[Dict[str, Any]]:
    """Parse Main Portfolio Realised Gain & Loss pages."""
    results: List[Dict[str, Any]] = []
    for pg in pages:
        txt = pg.extract_text() or ""
        lines = [l.strip() for l in txt.splitlines() if l.strip()]
        if not lines or lines[0] != "Realised Gain & Loss Statement":
            continue
        if any("JULIUS BAER INDIA PREMIER" in l for l in lines[:5]):
            continue
        if "No Transactions executed" in txt:
            continue

        section = ""
        for l in lines[:5]:
            if "Amount in" in l:
                section = l.replace("Amount in", "").strip()
                break

        rows = group_chars_into_rows(pg, y_min=124, y_max=558, y_tol=3.2)
        cur_cat = ""
        cur_subcat = ""
        pending_sec: List[str] = []
        pending_row: Optional[Dict[str, Any]] = None

        def _flush_rgl():
            nonlocal pending_row
            if pending_row is not None:
                results.append(pending_row)
                pending_row = None

        for _, r_chars in rows:
            line_txt = _chars_to_text(r_chars)
            if is_footer_or_header_noise(line_txt):
                continue
            b = bucket_row(r_chars, MAIN_RGL_COLS)
            sec = b["security"]
            x0 = first_nonspace_x0(r_chars, 248)
            qty = parse_number(b["quantity"])
            tb = parse_number(b["total_buy"])
            ts = parse_number(b["total_sell"])

            if sec and (sec.endswith(" Total") or sec == "Grand Total"):
                _flush_rgl()
                pending_sec.clear()
                continue

            if x0 is not None and x0 <= 28.0 and qty is None:
                _flush_rgl()
                pending_sec.clear()
                cur_cat = _chars_to_text([c for c in r_chars if c["x0"] < 790])
                continue

            if x0 is not None and 28.0 < x0 <= 33.2 and qty is None:
                _flush_rgl()
                pending_sec.clear()
                cur_subcat = _chars_to_text([c for c in r_chars if c["x0"] < 790])
                continue

            if qty is not None:
                _flush_rgl()
                full_sec = join_wrapped_text(pending_sec + ([sec] if sec else []))
                pending_sec.clear()
                pending_row = {
                    "Statement Month": meta["statement_month"],
                    "Asset Class": section,
                    "Category": cur_cat,
                    "Subcategory": cur_subcat or cur_cat,
                    "Security": full_sec,
                    "Quantity": qty,
                    "Avg. Purchase Rate": parse_number(b["avg_buy"]),
                    "Avg. Sell Rate": parse_number(b["avg_sell"]),
                    "Total Purchase Amount": tb,
                    "Total Sell Amount": ts,
                    "Long Term Gain/Loss": parse_number(b["long_term"]),
                    "Short Term Gain/Loss": parse_number(b["short_term"]),
                    "Absolute %": parse_number(b["abs_pct"]),
                }
            elif sec:
                if pending_row is not None and not pending_sec:
                    pending_row["Security"] = join_wrapped_text([pending_row["Security"], sec])
                else:
                    pending_sec.append(sec)

        _flush_rgl()
    return results


# ---------------------------------------------------------------------------
# PMS Section Parsers
# ---------------------------------------------------------------------------

def parse_pms_exec_summary(pages: List[Any], meta: Dict[str, Any]) -> List[Dict[str, Any]]:
    """Parse PMS Executive Summary (Portfolio Performance bridge & benchmark)."""
    rows_out: List[Dict[str, Any]] = []
    for pg in pages:
        txt = pg.extract_text() or ""
        lines = [l.strip() for l in txt.splitlines() if l.strip()]
        if not (lines and lines[0] == "Executive Summary" and any("JULIUS BAER INDIA PREMIER" in l for l in lines[:5])):
            continue

        left_rows = group_chars_into_rows(pg, y_min=130, y_max=450, x_min=0, x_max=340, y_tol=3.5)
        kv: Dict[str, Optional[float]] = {}
        opening_date = ""
        closing_date = ""
        benchmark_name = ""

        for _, r_chars in left_rows:
            b = bucket_row(r_chars, [("k", 0, 225), ("v", 225, 340)])
            k = b["k"]
            v = parse_number(b["v"])
            if not k:
                continue
            if k.startswith("Market Value as of"):
                d_str = k.replace("Market Value as of", "").strip()
                if not opening_date:
                    opening_date = normalize_date_str(d_str)
                    kv["Opening Market Value"] = v
                else:
                    closing_date = normalize_date_str(d_str)
                    kv["Closing Market Value"] = v
            elif "Capital In" in k:
                kv["Capital In/Out"] = v
            elif k == "Realized Gain":
                kv["Realized Gain"] = v
            elif k == "Unrealized Gain":
                kv["Unrealized Gain"] = v
            elif "Gain Prior" in k:
                kv["Gain Prior to Take-over"] = v
            elif k == "Income":
                kv["Income"] = v
            elif "Fees And Expenses" in k:
                kv["Fees And Expenses"] = v
            elif k == "Accrued Income":
                kv["Accrued Income"] = v
            elif k == "Portfolio":
                kv["Portfolio Return %"] = v
            elif "BSE" in k or "Benchmark" in k or "Index" in k or "Indices" in k:
                benchmark_name = k
                kv["Benchmark Return %"] = v

        rows_out.append({
            "Statement Month": meta["statement_month"],
            "As On Date": meta["as_on_date"],
            "Strategy Name": meta["pms_strategy"],
            "PMS Account Code": meta["pms_account_code"],
            "Opening Date": opening_date,
            "Opening Market Value": kv.get("Opening Market Value"),
            "Capital In/Out": kv.get("Capital In/Out"),
            "Realized Gain": kv.get("Realized Gain"),
            "Unrealized Gain": kv.get("Unrealized Gain"),
            "Gain Prior to Take-over": kv.get("Gain Prior to Take-over"),
            "Income": kv.get("Income"),
            "Fees And Expenses": kv.get("Fees And Expenses"),
            "Accrued Income": kv.get("Accrued Income"),
            "Closing Date": closing_date,
            "Closing Market Value": kv.get("Closing Market Value"),
            "Portfolio Return %": kv.get("Portfolio Return %"),
            "Benchmark Name": benchmark_name,
            "Benchmark Return %": kv.get("Benchmark Return %"),
        })
    return rows_out


PMS_HOLDING_COLS = [
    ("instrument", 0, 200),
    ("quantity", 200, 275),
    ("avg_price", 275, 345),
    ("holding_cost", 345, 425),
    ("price_nav", 425, 495),
    ("market_value", 495, 575),
    ("dividend_int", 575, 645),
    ("abs_gl", 645, 712),
    ("abs_gl_pct", 712, 756),
    ("si_returns", 756, 798),
    ("alloc_pct", 798, 845),
]


def parse_pms_holdings(pages: List[Any], meta: Dict[str, Any]) -> Dict[str, Any]:
    """Parse PMS Holding Statement pages."""
    holdings: List[Dict[str, Any]] = []
    totals: Dict[str, Dict[str, Any]] = {}
    cur_cat = ""

    for pg in pages:
        txt = pg.extract_text() or ""
        lines = [l.strip() for l in txt.splitlines() if l.strip()]
        if not (lines and lines[0] == "Holding Statement" and any("JULIUS BAER INDIA PREMIER" in l for l in lines[:5])):
            continue

        asset_class = ""
        for l in lines[:5]:
            if "Amount in" in l:
                asset_class = l.replace("Amount in", "").strip()
                break

        rows = group_chars_into_rows(pg, y_min=160, y_max=558, y_tol=3.2)
        name_buf: List[str] = []
        last_holding_y: Optional[float] = None

        for y_top, r_chars in rows:
            line_txt = _chars_to_text(r_chars)
            if is_footer_or_header_noise(line_txt) or "For third party products" in line_txt:
                continue

            b = bucket_row(r_chars, PMS_HOLDING_COLS)
            inst = b["instrument"]
            x0 = first_nonspace_x0(r_chars, 200)
            hc = parse_number(b["holding_cost"])
            mv = parse_number(b["market_value"])
            al = parse_number(b["alloc_pct"])

            if inst and (inst == "Grand Total" or inst.endswith(" Total")):
                name_buf.clear()
                last_holding_y = None
                totals[inst] = {"holding_cost": hc, "market_value": mv, "alloc_pct": al}
                continue

            # Category header in PMS (e.g. Direct Equity, Mutual Funds, Others) has x0 <= 27.5 and no Quantity
            if inst and x0 is not None and x0 <= 27.5 and not b["quantity"]:
                name_buf.clear()
                last_holding_y = None
                cur_cat = inst
                totals[f"{asset_class}::{cur_cat}"] = {"holding_cost": hc, "market_value": mv, "alloc_pct": al}
                continue

            if hc is not None or mv is not None or al is not None:
                full_name = join_wrapped_text(name_buf + ([inst] if inst else []))
                name_buf.clear()
                holdings.append({
                    "Statement Month": meta["statement_month"],
                    "As On Date": meta["as_on_date"],
                    "Strategy Name": meta["pms_strategy"],
                    "PMS Account Code": meta["pms_account_code"],
                    "Asset Class": asset_class,
                    "Category": cur_cat,
                    "Instrument Name": full_name,
                    "Total Holding": parse_number(b["quantity"]),
                    "Avg. Price/NAV": parse_number(b["avg_price"]),
                    "Holding Cost": hc,
                    "Price/NAV": parse_number(b["price_nav"]),
                    "Market Value": mv,
                    "Dividend/Interest": parse_number(b["dividend_int"]),
                    "Absolute G/L": parse_number(b["abs_gl"]),
                    "Absolute G/L %": parse_number(b["abs_gl_pct"]),
                    "SI Returns %": parse_number(b["si_returns"]),
                    "Alloc %": al,
                })
                last_holding_y = y_top
            elif inst:
                # Wrapped line below the previous holding row (within ~12pt) belongs to that holding
                if holdings and last_holding_y is not None and (y_top - last_holding_y) < 12.5 and not name_buf:
                    holdings[-1]["Instrument Name"] = join_wrapped_text([holdings[-1]["Instrument Name"], inst])
                else:
                    name_buf.append(inst)

    return {"holdings": holdings, "totals": totals}


PMS_TXN_COLS = [
    ("instrument", 0, 300),
    ("txn_date", 300, 395),
    ("txn_type", 395, 485),
    ("quantity", 485, 565),
    ("rate", 565, 650),
    ("amount", 650, 745),
    ("charges", 745, 845),
]

PMS_BANK_COLS = [
    ("date", 0, 103.5),
    ("particulars", 103.5, 300),
    ("deposit", 300, 435),
    ("withdrawal", 435, 535),
    ("balance", 535, 622.5),
    ("remarks", 622.5, 845),
]


def parse_pms_transactions(pages: List[Any], meta: Dict[str, Any]) -> Dict[str, Any]:
    """Parse PMS Equity Transactions and PMS Bank Ledger."""
    inv_txns: List[Dict[str, Any]] = []
    bank_txns: List[Dict[str, Any]] = []
    bank_summary: Dict[str, Any] = {}
    cur_bank_account = ""
    cur_cat = ""
    last_instrument = ""

    for pg in pages:
        txt = pg.extract_text() or ""
        lines = [l.strip() for l in txt.splitlines() if l.strip()]
        if not (lines and lines[0] == "Transaction Statement" and any("JULIUS BAER INDIA PREMIER" in l for l in lines[:5])):
            continue
        if "No Transactions executed" in txt:
            continue

        section = ""
        for l in lines[:5]:
            if "Amount in" in l:
                section = l.replace("Amount in", "").strip()
                break

        if section == "Bank":
            rows = group_chars_into_rows(pg, y_min=140, y_max=558, y_tol=3.2)
            current_entry: Optional[Dict[str, Any]] = None
            for _, r_chars in rows:
                line_txt = _chars_to_text(r_chars)
                if is_footer_or_header_noise(line_txt):
                    continue
                m_ba = re.search(r"Bank Transaction For\s+(.+?)\s+as per our records", line_txt)
                if m_ba:
                    cur_bank_account = m_ba.group(1).strip()
                    continue
                b = bucket_row(r_chars, PMS_BANK_COLS)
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
                        "PMS Account Code": meta["pms_account_code"],
                        "Bank Account": cur_bank_account,
                        "Date": normalize_date_str(b["date"]),
                        "Particulars": b["particulars"],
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

        # PMS Investment transactions
        rows = group_chars_into_rows(pg, y_min=142, y_max=558, y_tol=3.2)
        for _, r_chars in rows:
            line_txt = _chars_to_text(r_chars)
            if is_footer_or_header_noise(line_txt):
                continue
            b = bucket_row(r_chars, PMS_TXN_COLS)
            if not b["txn_date"] and b["instrument"]:
                # Category header e.g. Direct Equity / Mutual Funds (or wrapped name)
                if b["instrument"] in ("Direct Equity", "Mutual Funds", "Others"):
                    cur_cat = b["instrument"]
                    last_instrument = ""
                elif inv_txns:
                    inv_txns[-1]["Instrument Name"] = join_wrapped_text([inv_txns[-1]["Instrument Name"], b["instrument"]])
                    last_instrument = inv_txns[-1]["Instrument Name"]
                continue
            if not b["txn_date"]:
                continue

            inst_name = b["instrument"] or last_instrument
            if b["instrument"]:
                last_instrument = b["instrument"]

            inv_txns.append({
                "Statement Month": meta["statement_month"],
                "PMS Account Code": meta["pms_account_code"],
                "Asset Class": section,
                "Category": cur_cat,
                "Instrument Name": inst_name,
                "Transaction Date": normalize_date_str(b["txn_date"]),
                "Type": b["txn_type"],
                "Quantity": parse_number(b["quantity"]),
                "Rate": parse_number(b["rate"]),
                "Amount": parse_number(b["amount"]),
                "STT+Stamp Duty+TDS": parse_number(b["charges"]),
            })

    return {
        "transactions": inv_txns,
        "bank_transactions": bank_txns,
        "bank_summary": bank_summary,
    }


PMS_RGL_COLS = [
    ("security", 0, 280),
    ("quantity", 280, 345),
    ("avg_buy", 345, 412),
    ("avg_sell", 412, 480),
    ("total_buy", 480, 568),
    ("total_sell", 568, 658),
    ("long_term", 658, 742),
    ("short_term", 742, 845),
]


def parse_pms_rgl(pages: List[Any], meta: Dict[str, Any]) -> List[Dict[str, Any]]:
    """Parse PMS Realised Gain & Loss Statement pages."""
    results: List[Dict[str, Any]] = []
    for pg in pages:
        txt = pg.extract_text() or ""
        lines = [l.strip() for l in txt.splitlines() if l.strip()]
        if not (lines and lines[0] == "Realised Gain & Loss Statement" and any("JULIUS BAER INDIA PREMIER" in l for l in lines[:5])):
            continue
        if "No Transactions executed" in txt:
            continue

        section = ""
        for l in lines[:5]:
            if "Amount in" in l:
                section = l.replace("Amount in", "").strip()
                break

        rows = group_chars_into_rows(pg, y_min=150, y_max=558, y_tol=3.2)
        pending_sec: List[str] = []
        for _, r_chars in rows:
            line_txt = _chars_to_text(r_chars)
            if is_footer_or_header_noise(line_txt):
                continue
            b = bucket_row(r_chars, PMS_RGL_COLS)
            sec = b["security"]
            if sec and (sec.endswith(" Total") or sec == "Grand Total"):
                pending_sec.clear()
                continue
            qty = parse_number(b["quantity"])
            if qty is not None:
                full_sec = join_wrapped_text(pending_sec + ([sec] if sec else []))
                pending_sec.clear()
                results.append({
                    "Statement Month": meta["statement_month"],
                    "PMS Account Code": meta["pms_account_code"],
                    "Asset Class": section,
                    "Security": full_sec,
                    "Quantity": qty,
                    "Avg. Purchase Rate": parse_number(b["avg_buy"]),
                    "Avg. Sell Rate": parse_number(b["avg_sell"]),
                    "Total Purchase Amount": parse_number(b["total_buy"]),
                    "Total Sell Amount": parse_number(b["total_sell"]),
                    "Long Term Gain/Loss": parse_number(b["long_term"]),
                    "Short Term Gain/Loss": parse_number(b["short_term"]),
                })
            elif sec:
                pending_sec.append(sec)
    return results


# ---------------------------------------------------------------------------
# Master Statement Parser & Reconciliation Validator
# ---------------------------------------------------------------------------

def validate_parsed_statement(parsed: Dict[str, Any]) -> Tuple[str, List[str]]:
    """Cross-check extracted holding sums and bank ledgers against statement totals."""
    issues: List[str] = []

    # 1. Main Holdings MV sum vs Grand Total & Executive Summary Portfolio MV
    main_holdings = parsed["holdings_main"]
    sum_main_mv = sum(h["Market Value"] or 0.0 for h in main_holdings)
    gt_mv = parsed.get("_totals", {}).get("main_holdings", {}).get("Grand Total", {}).get("market_value")
    if gt_mv is not None and abs(sum_main_mv - gt_mv) > 25.0:
        issues.append(f"Main Holdings MV sum ({sum_main_mv:,.2f}) != Grand Total ({gt_mv:,.2f})")

    exec_tot = next((r for r in parsed["executive_summary_asset_class"] if r["Asset Class"] == "Portfolio"), None)
    if exec_tot and exec_tot.get("Market Value") is not None and gt_mv is not None:
        if abs(exec_tot["Market Value"] - gt_mv) > 25.0:
            issues.append(f"Exec Summary MV ({exec_tot['Market Value']:,.2f}) != Holdings Grand Total ({gt_mv:,.2f})")

    # 2. PMS Holdings MV sum vs PMS Grand Total & PMS Exec Summary Closing MV
    pms_holdings = parsed["holdings_pms"]
    sum_pms_mv = sum(h["Market Value"] or 0.0 for h in pms_holdings)
    pms_gt_mv = parsed.get("_totals", {}).get("pms_holdings", {}).get("Grand Total", {}).get("market_value")
    if pms_gt_mv is not None and abs(sum_pms_mv - pms_gt_mv) > 25.0:
        issues.append(f"PMS Holdings MV sum ({sum_pms_mv:,.2f}) != PMS Grand Total ({pms_gt_mv:,.2f})")

    pms_es = parsed["pms_executive_summary"][0] if parsed["pms_executive_summary"] else None
    if pms_es and pms_es.get("Closing Market Value") is not None and pms_gt_mv is not None:
        if abs(pms_es["Closing Market Value"] - pms_gt_mv) > 25.0:
            issues.append(
                f"PMS Exec Summary Closing MV ({pms_es['Closing Market Value']:,.2f}) != PMS Holdings Grand Total ({pms_gt_mv:,.2f})"
            )

    # 3. Main Bank Ledger reconciliation
    main_bank = parsed["bank_transactions_main"]
    main_bsum = parsed.get("_totals", {}).get("main_bank", {})
    if main_bank and main_bsum:
        dep_sum = sum(r["Deposit Amount"] or 0.0 for r in main_bank)
        wdr_sum = sum(r["Withdrawals Amount"] or 0.0 for r in main_bank)
        if main_bsum.get("total_deposit") is not None and abs(dep_sum - main_bsum["total_deposit"]) > 1.0:
            issues.append(f"Main Bank deposits ({dep_sum:,.2f}) != Grand Total ({main_bsum['total_deposit']:,.2f})")
        if main_bsum.get("total_withdrawal") is not None and abs(wdr_sum - main_bsum["total_withdrawal"]) > 1.0:
            issues.append(f"Main Bank withdrawals ({wdr_sum:,.2f}) != Grand Total ({main_bsum['total_withdrawal']:,.2f})")

    # 4. PMS Bank Ledger reconciliation
    pms_bank = parsed["bank_transactions_pms"]
    pms_bsum = parsed.get("_totals", {}).get("pms_bank", {})
    if pms_bank and pms_bsum:
        dep_sum = sum(r["Deposit Amount"] or 0.0 for r in pms_bank)
        wdr_sum = sum(r["Withdrawals Amount"] or 0.0 for r in pms_bank)
        if pms_bsum.get("total_deposit") is not None and abs(dep_sum - pms_bsum["total_deposit"]) > 1.0:
            issues.append(f"PMS Bank deposits ({dep_sum:,.2f}) != Grand Total ({pms_bsum['total_deposit']:,.2f})")
        if pms_bsum.get("total_withdrawal") is not None and abs(wdr_sum - pms_bsum["total_withdrawal"]) > 1.0:
            issues.append(f"PMS Bank withdrawals ({wdr_sum:,.2f}) != Grand Total ({pms_bsum['total_withdrawal']:,.2f})")

    status = "PASSED" if not issues else f"WARNINGS ({len(issues)})"
    return status, issues


def parse_statement_pdf(pdf_obj, pdf_path: str, is_encrypted: bool, password: str, parser_version: str) -> Dict[str, Any]:
    """Parse all sections from an already-opened pdfplumber PDF object (Legacy 2019-2022 or Modern 2022-2026)."""
    import os
    deduped_pages = [p.dedupe_chars(tolerance=1) for p in pdf_obj.pages]

    # Auto-detect Legacy all-caps format (Dec 2019 – Nov 2022)
    is_legacy = any(
        (pg.extract_text() or "").lstrip().startswith("EXECUTIVE SUMMARY")
        for pg in deduped_pages[:12]
    )
    if is_legacy:
        from .legacy_parser import parse_legacy_statement
        return parse_legacy_statement(deduped_pages, pdf_path, is_encrypted, password, parser_version)

    filename = os.path.basename(pdf_path)
    meta = parse_statement_metadata(deduped_pages, filename)

    exec_p6_page = next(
        (
            pg for pg in deduped_pages[:12]
            if (pg.extract_text() or "").lstrip().startswith("Executive Summary")
            and "Portfolio Summary" in (pg.extract_text() or "")
        ),
        None,
    )
    p6_data = parse_exec_summary_p6(exec_p6_page, meta) if exec_p6_page is not None else {"asset_class_summary": [], "net_receipts": []}
    breakup_portfolio = parse_breakup_of_portfolio(deduped_pages, meta)
    breakup_aum = parse_breakup_of_aum(deduped_pages, meta)
    main_hold_res = parse_main_holdings(deduped_pages, meta)
    main_txn_res = parse_main_transactions(deduped_pages, meta)
    main_rgl = parse_main_rgl(deduped_pages, meta)

    pms_exec = parse_pms_exec_summary(deduped_pages, meta)
    pms_hold_res = parse_pms_holdings(deduped_pages, meta)
    pms_txn_res = parse_pms_transactions(deduped_pages, meta)
    pms_rgl = parse_pms_rgl(deduped_pages, meta)

    parsed = {
        "meta": {
            **meta,
            "file_size": os.path.getsize(pdf_path),
            "password_protected": is_encrypted,
            "password": password if is_encrypted else "",
            "parser_version": parser_version,
            "successfully_parsed": True,
        },
        "executive_summary_asset_class": p6_data["asset_class_summary"],
        "executive_summary_net_receipts": p6_data["net_receipts"],
        "executive_summary_breakup_portfolio": breakup_portfolio,
        "executive_summary_aum_by_account": breakup_aum,
        "holdings_main": main_hold_res["holdings"],
        "transactions_main": main_txn_res["transactions"],
        "bank_transactions_main": main_txn_res["bank_transactions"],
        "realised_gain_loss_main": main_rgl,
        "pms_executive_summary": pms_exec,
        "holdings_pms": pms_hold_res["holdings"],
        "transactions_pms": pms_txn_res["transactions"],
        "bank_transactions_pms": pms_txn_res["bank_transactions"],
        "realised_gain_loss_pms": pms_rgl,
        "_totals": {
            "main_holdings": main_hold_res["totals"],
            "main_bank": main_txn_res["bank_summary"],
            "pms_holdings": pms_hold_res["totals"],
            "pms_bank": pms_txn_res["bank_summary"],
        },
    }

    val_status, val_issues = validate_parsed_statement(parsed)
    parsed["meta"]["validation_status"] = val_status
    parsed["meta"]["validation_issues"] = val_issues
    return parsed
