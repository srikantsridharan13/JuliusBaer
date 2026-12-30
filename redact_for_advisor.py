#!/usr/bin/env python3
"""
Second-Opinion Shareable Redactor (.docx & .xlsx)

Strips ALL personal, account, banking, RM, and current distributor/wealth-manager
identifiers from:
  1. Portfolio Summary (.docx exported from Google Doc)
  2. Latest Monthly Statement (.xlsx)

Preserves all financial figures, asset allocations, scheme/security holdings,
ISINs, XIRRs, fees, taxes, and formatting, and runs an automated zero-leak
verification scan across all XML parts, cells, hyperlinks, and metadata.
"""

import argparse
import logging
import os
import re
import zipfile
import xml.etree.ElementTree as ET
from typing import Dict, List, Sequence, Tuple

import openpyxl

logger = logging.getLogger("jb.redact")

DEFAULT_XLSX = (
    r"G:\My Drive\Personal\Family\Amma\Julius Baer\Extracted Data"
    r"\2026_archive\by_month\2026_11_November_2026.xlsx"
)
DEFAULT_OUTDIR = r"G:\My Drive\Personal\Family\Amma\Julius Baer\Shareable_Second_Opinion"

# Ordered longest-first / most-specific-first regex replacements
TEXT_REPLACEMENTS: List[Tuple[re.Pattern, str]] = [
    # Google URLs & local file / folder references
    (re.compile(r"https?://docs\.google\.com/\S+", re.I), "[LINK_REMOVED]"),
    (re.compile(r"Julius_Baer_All_Years_2020_2026\.xlsx", re.I), "Consolidated_MultiYear_Workbook_Redacted.xlsx"),
    (re.compile(r"UNIFI_Fund_Flow_2009_2019(?:\s+Google\s+Sheet)?", re.I), "Peer_AIF_Benchmark_Workbook_Redacted.xlsx"),
    (re.compile(r"2026\.07\.17_JB_MeetingNotes\.txt", re.I), "July_2026_Advisor_Meeting_Notes"),
    (re.compile(r"2026\.12\.09_StatementOfAccount_TrueNorth_241\.csv", re.I), "Credit_AIF_StatementOfAccount.csv"),
    (re.compile(r"L313999_20261207\.pdf", re.I), "Redacted_Monthly_Statement_2026_11"),
    (re.compile(r"2026_statements", re.I), "recent_statements"),
    (re.compile(r"JuliusBaer\s+Statements\s+Summary", re.I), "historical_statements"),
    (re.compile(r"extracted_data_all_years/?", re.I), "redacted_export/"),
    (re.compile(r"\.cache_all_years/?", re.I), "cache/"),
    (re.compile(r"\.DO_NOT_USE_\S*", re.I), "internal_cache"),
    (re.compile(r"JB_(?:All_Transactions_in_FY|Realised_GL_Details_in_FY|Portfolio\s+Summary\s+FY20-25)\.xlsx", re.I), "Annual_FY_Ledger_Redacted.xlsx"),
    (re.compile(r"(?:Income-Statement|Bank-Book)\.xlsx", re.I), "Annual_Statement_Redacted.xlsx"),
    (re.compile(r"UNIFI/Extracted Data/csv/?", re.I), "peer_benchmark_export/"),
    (re.compile(r"\bunifi_new_pms_83387mfnd\.csv\b", re.I), "peer_pms_rollover.csv"),
    (re.compile(r"\b(?:true_north_241_transactions|true_north_241_summary)\.csv\b", re.I), "credit_aif_ledger.csv"),

    # Client names (full & partial)
    (re.compile(r"Hema\s+Sridharan\s+Complete\s+POA", re.I), "Primary Client Complete POA"),
    (re.compile(r"Hema\s+Sridharan", re.I), "Primary Client"),
    (re.compile(r"P\.?\s*K\.?\s*Sridharan", re.I), "Prior Account Holder"),
    (re.compile(r"P\.?\s*S\.?\s*Srikant", re.I), "[REDACTED_NOMINEE]"),
    (re.compile(r"\b(?:Hema|Sridharan|Srikant)\b", re.I), "Primary Client"),

    # RM / Signatory / Intermediary names
    (re.compile(r"Satishkumar\s+krishnamoorthy", re.I), "[REDACTED_SIGNATORY]"),
    (re.compile(r"\b(?:Satishkumar|krishnamoorthy|Govindarajan|Tadavarthy)\b", re.I), "[REDACTED_NAME]"),
    (re.compile(r"\bRM\s+KRISHNA\b|\bKRISHNA\b", re.I), "[REDACTED_RM]"),

    # PAN, Aadhaar, CKYC, Demat DP/BO IDs
    (re.compile(r"\b[A-Z]{5}[0-9]{4}[A-Z]\b"), "[REDACTED_PAN]"),
    (re.compile(r"\bIN30\d{12,14}\b"), "[REDACTED_DEMAT]"),
    (re.compile(r"\b120\d{13}\b"), "[REDACTED_DEMAT]"),

    # Bank Account Numbers, IFSCs, UTRs
    (re.compile(r"HDFC\s+BANK\s*-\s*50200048634543", re.I), "Bank Account (Primary POA) - [REDACTED]"),
    (re.compile(r"AXIS\s*-\s*921020028431176", re.I), "PMS Bank Account - [REDACTED]"),
    (re.compile(r"\b(?:50200048634543|921020028431176|00042030001489|0131055173200|50200106939300)\b"), "[REDACTED_BANK_AC]"),
    (re.compile(r"\b[A-Z]{4}0[A-Z0-9]{6}\b"), "[REDACTED_IFSC]"),
    (re.compile(r"\b(?:AXOMC|UTIBR|HDFCR)[A-Z0-9]{8,}\b"), "[REDACTED_UTR]"),

    # Folio Numbers, PMS Client IDs, Account Codes
    (re.compile(r"\bFolio\s+241\b", re.I), "Credit Fund Folio [REDACTED]"),
    (re.compile(r"\b\d{5,10}/\d{2}\b"), "[REDACTED_FOLIO]"),
    (re.compile(r"(?<![A-Za-z0-9])(?:L313999|L36427|83387MFND|3910356|11274416|1610063|30023853)(?![A-Za-z0-9])", re.I), "[REDACTED_ACCOUNT]"),
    (re.compile(r"\b(?:100120|16428|16439|132364)\b"), "[REDACTED_ID]"),

    # ARN / EUIN / Contact details / Address fragments
    (re.compile(r"\bARN[-:\s]*\d{3,8}\b", re.I), "[REDACTED_ARN]"),
    (re.compile(r"\bEUIN[-:\s]*E?\d{5,8}\b", re.I), "[REDACTED_EUIN]"),
    (re.compile(r"\b[\w.+-]+@[\w-]+\.[\w.-]+\b"), "[REDACTED_EMAIL]"),
    (re.compile(r"(?:Kandan\s+Garden|Ponniamman\s+Koil\s+Street|Classic\s+Chettinad|Cenotaph|Kottur|Teynampet|Kakani\s+Towers)", re.I), "[REDACTED_ADDRESS]"),

    # Current Wealth Manager / Distributor & Peer Manager names
    (re.compile(r"Julius\s+Baer\s+India\s+Equity\s+Fund\s+1", re.I), "Current WM India Equity Fund 1"),
    (re.compile(r"Julius\s+Baer\s+India\s+Premier\s+Opportunities\s+Portfolio", re.I), "Current WM Premier Opportunities PMS"),
    (re.compile(r"Julius\s+Baer\s+Wealth\s+Advisors", re.I), "Current Wealth Manager"),
    (re.compile(r"Julius\s+Baer", re.I), "Current Wealth Manager"),
    (re.compile(r"\bJBWA\b"), "CWM"),
    (re.compile(r"\bJB\b"), "CWM"),
    (re.compile(r"UNIFI\s+Dynamic\s+Asset\s+Allocation\s+Fund", re.I), "Peer Dynamic Asset Allocation Fund"),
    (re.compile(r"UNIFI\s+High\s+Yield\s+Fund", re.I), "Peer High Yield Credit AIF"),
    (re.compile(r"UNIFI\s+HYF", re.I), "Peer HYF AIF"),
    (re.compile(r"UNIFI\s+Capital", re.I), "Peer Wealth Manager"),
    (re.compile(r"\bUNIFI\b", re.I), "Peer Manager"),
]

# Post-cleanup to smooth redundant brackets like "([REDACTED_ACCOUNT])" -> ""
CLEANUP_REPLACEMENTS: List[Tuple[re.Pattern, str]] = [
    (re.compile(r"\s*\(`?\[REDACTED_ACCOUNT\]`?\s*→\s*Consolidated\s+Account\s*`?\[REDACTED_ACCOUNT\]`?\s*/\s*POA\s*`?\[REDACTED_ID\]`?,\s*MF\s+Exe\s*`?\[REDACTED_ID\]`?,\s*PMS\s*`?\[REDACTED_ID\]`?\s*\)"), " (Prior Family Account -> Consolidated Accounts)"),
    (re.compile(r"\(Succession from Prior Account Holder `\[REDACTED_ACCOUNT\]`"), "(Succession from Prior Account Holder"),
    (re.compile(r"Credit Fund Folio \[REDACTED\] SOA Verification"), "Credit Fund SOA Verification"),
    (re.compile(r"Primary Client Complete POA"), "Client Portfolio (Complete POA)"),
    (re.compile(r"\bPrimary Client\b"), "Client"),
    (re.compile(r"\bClient:\s*Client\b"), "Client: Anonymized Portfolio"),
    (re.compile(r"\bCWM's\b"), "CWM's"),
    (re.compile(r"`\[REDACTED_PAN\]`"), "[REDACTED_PAN]"),
    (re.compile(r"`\[REDACTED_ACCOUNT\]`"), "[REDACTED_ACCOUNT]"),
]

# Strict audit: NONE of these patterns may appear anywhere in final redacted files
FORBIDDEN_AUDIT_PATTERNS: Dict[str, re.Pattern] = {
    "client_name": re.compile(r"\b(?:hema|sridharan|srikant|satishkumar|krishnamoorthy|govindarajan|tadavarthy)\b", re.I),
    "pan": re.compile(r"\b[A-Z]{5}[0-9]{4}[A-Z]\b"),
    "account_or_folio": re.compile(r"L313999|L36427|16428|16439|100120|3910356|11274416|1610063|132364|83387MFND|6123447/04|Folio\s*241|30023853", re.I),
    "bank_or_ifsc": re.compile(r"50200048634543|921020028431176|00042030001489|0131055173200|50200106939300|UTIB0000653|AXOMC311|UTIBR620", re.I),
    "demat_id": re.compile(r"IN30\d{12,14}|120\d{13}"),
    "distributor_or_firm": re.compile(r"julius\s*baer|\bjbwa\b|\bjb\b|\bunifi\b", re.I),
    "google_urls": re.compile(r"docs\.google\.com|1mlfovbbMjPl|1gm6nTy0I4UV|1eCNGOiz0RzG", re.I),
    "arn_or_email": re.compile(r"\bARN[-:\s]*\d{3,8}\b|[\w.+-]+@[\w-]+\.[\w.-]+", re.I),
}

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"


def redact_string(text: str) -> str:
    if not text:
        return text
    out = text
    for pat, repl in TEXT_REPLACEMENTS:
        out = pat.sub(repl, out)
    for pat, repl in CLEANUP_REPLACEMENTS:
        out = pat.sub(repl, out)
    return out


def _unwrap_hyperlinks(elem: ET.Element) -> None:
    """Replace <w:hyperlink> containers with their child <w:r> elements."""
    for parent in elem.iter():
        children = list(parent)
        if not any(c.tag == f"{{{W_NS}}}hyperlink" for c in children):
            continue
        new_children: List[ET.Element] = []
        for child in children:
            if child.tag == f"{{{W_NS}}}hyperlink":
                for sub in list(child):
                    # Clear blue underline hyperlink styling if present, keep font/bold
                    rpr = sub.find(f"{{{W_NS}}}rPr")
                    if rpr is not None:
                        rstyle = rpr.find(f"{{{W_NS}}}rStyle")
                        if rstyle is not None and rstyle.attrib.get(f"{{{W_NS}}}val") == "Hyperlink":
                            rpr.remove(rstyle)
                        u = rpr.find(f"{{{W_NS}}}u")
                        if u is not None:
                            rpr.remove(u)
                    new_children.append(sub)
            else:
                new_children.append(child)
        parent[:] = new_children


def _redact_docx_paragraph(p: ET.Element) -> None:
    """Redact text across <w:t> runs inside a paragraph, catching cross-run tokens cleanly."""
    t_nodes = list(p.iter(f"{{{W_NS}}}t"))
    if not t_nodes:
        return
    # Collect spans
    spans: List[Tuple[int, int, ET.Element]] = []
    pos = 0
    parts: List[str] = []
    for t in t_nodes:
        s = t.text or ""
        parts.append(s)
        spans.append((pos, pos + len(s), t))
        pos += len(s)
    full = "".join(parts)
    red = redact_string(full)
    if red == full:
        return

    # If simple per-run replacement resolves all redactions, prefer keeping run boundaries intact
    per_run_red = "".join(redact_string(t.text or "") for t in t_nodes)
    if redact_string(per_run_red) == red and per_run_red == red:
        for t in t_nodes:
            new_s = redact_string(t.text or "")
            if new_s != (t.text or ""):
                t.text = new_s
                t.attrib["{http://www.w3.org/XML/1998/namespace}space"] = "preserve"
        return

    # Cross-run match: place redacted paragraph text cleanly in the first text node and clear others
    # while copying style from the first non-empty run.
    t_nodes[0].text = red
    t_nodes[0].attrib["{http://www.w3.org/XML/1998/namespace}space"] = "preserve"
    for t in t_nodes[1:]:
        t.text = ""


def redact_docx(src_docx: str, dst_docx: str) -> None:
    """Produce an anonymized .docx from src_docx, stripping PII, URLs, and file metadata."""
    os.makedirs(os.path.dirname(dst_docx), exist_ok=True)
    # Register common namespaces so XML stays clean
    for prefix, uri in (
        ("w", W_NS),
        ("r", R_NS),
        ("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006"),
        ("w14", "http://schemas.microsoft.com/office/word/2010/wordml"),
        ("w15", "http://schemas.microsoft.com/office/word/2012/wordml"),
        ("w16cid", "http://schemas.microsoft.com/office/word/2016/wordml/cid"),
        ("wp", "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"),
        ("a", "http://schemas.openxmlformats.org/drawingml/2006/main"),
        ("pic", "http://schemas.openxmlformats.org/drawingml/2006/picture"),
        ("o", "urn:schemas-microsoft-com:office:office"),
        ("v", "urn:schemas-microsoft-com:vml"),
        ("w10", "urn:schemas-microsoft-com:office:word"),
        ("m", "http://schemas.openxmlformats.org/officeDocument/2006/math"),
        ("wne", "http://schemas.microsoft.com/office/word/2006/wordml"),
        ("sl", "http://schemas.openxmlformats.org/schemaLibrary/2006/main"),
        ("c", "http://schemas.openxmlformats.org/drawingml/2006/chart"),
        ("lc", "http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas"),
        ("dgm", "http://schemas.openxmlformats.org/drawingml/2006/diagram"),
        ("wps", "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"),
        ("wpg", "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"),
        ("w16", "http://schemas.microsoft.com/office/word/2018/wordml"),
        ("w16cex", "http://schemas.microsoft.com/office/word/2018/wordml/cex"),
        ("cr", "http://schemas.microsoft.com/office/comments/2020/reactions"),
    ):
        ET.register_namespace(prefix, uri)

    with zipfile.ZipFile(src_docx, "r") as zin, zipfile.ZipFile(dst_docx, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            raw = zin.read(item.filename)
            fn = item.filename

            if fn.endswith("document.xml") or fn.startswith("word/header") or fn.startswith("word/footer"):
                root = ET.fromstring(raw)
                _unwrap_hyperlinks(root)
                for p in root.iter(f"{{{W_NS}}}p"):
                    _redact_docx_paragraph(p)
                raw = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            elif fn == "word/_rels/document.xml.rels":
                root = ET.fromstring(raw)
                ET.register_namespace("", REL_NS)
                for rel in list(root):
                    if "hyperlink" in (rel.attrib.get("Type") or "").lower():
                        root.remove(rel)
                raw = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            elif fn.startswith("docProps/"):
                # Scrub creator / author / company metadata if present
                txt = raw.decode("utf-8", errors="ignore")
                txt = redact_string(txt)
                raw = txt.encode("utf-8")

            zout.writestr(item, raw)


def redact_xlsx(src_xlsx: str, dst_xlsx: str) -> None:
    """Produce an anonymized latest statement .xlsx preserving all values and styling."""
    os.makedirs(os.path.dirname(dst_xlsx), exist_ok=True)
    wb = openpyxl.load_workbook(src_xlsx)

    # Scrub workbook properties
    wb.properties.creator = "Anonymous Client"
    wb.properties.lastModifiedBy = "Anonymous Client"
    wb.properties.company = ""
    wb.properties.title = "Portfolio Statement (Redacted)"
    wb.properties.subject = "Second Opinion Review"
    wb.properties.keywords = ""

    for ws in wb.worksheets:
        # Remove sheet comments & hyperlinks if any
        for row in ws.iter_rows():
            for cell in row:
                if cell.hyperlink is not None:
                    cell.hyperlink = None
                if cell.comment is not None:
                    cell.comment = None
                v = cell.value
                if isinstance(v, str):
                    # Special handling for known identifier columns/cells
                    cell.value = redact_string(v)

        # Normalize Folio/ISIN header in Main Transactions if present
        for c in range(1, ws.max_column + 1):
            hdr = ws.cell(4, c).value
            if isinstance(hdr, str) and hdr.strip() == "Folio/ISIN":
                ws.cell(4, c).value = "ISIN / Ref (Folio Redacted)"

        # Clean up subtitle row 2 uniformly
        r2_val = ws.cell(2, 1).value
        if isinstance(r2_val, str):
            ws.cell(2, 1).value = re.sub(
                r"Source:\s*[^|]+",
                "Source: Redacted Monthly Portfolio Statement ",
                r2_val,
            )

    wb.save(dst_xlsx)


def audit_file_for_leaks(path: str) -> List[str]:
    """Scan every text stream in .docx or .xlsx for forbidden PII patterns."""
    texts: List[Tuple[str, str]] = []
    if path.lower().endswith(".docx"):
        with zipfile.ZipFile(path, "r") as zf:
            for item in zf.infolist():
                if item.filename.endswith((".xml", ".rels")):
                    raw = zf.read(item.filename).decode("utf-8", errors="ignore")
                    if item.filename.endswith(".rels") or item.filename.startswith("docProps/"):
                        texts.append((item.filename, raw))
                    else:
                        # Strip XML tags (avoids namespace URIs like schemas.openxmlformats.org)
                        stripped = re.sub(r"<[^>]+>", "", raw)
                        texts.append((item.filename + " (text)", stripped))
    elif path.lower().endswith(".xlsx"):
        wb = openpyxl.load_workbook(path, data_only=False)
        props = " ".join(
            str(getattr(wb.properties, attr, "") or "")
            for attr in ("creator", "lastModifiedBy", "title", "subject", "company", "keywords", "description")
        )
        texts.append(("workbook.properties", props))
        for ws in wb.worksheets:
            for r in range(1, ws.max_row + 1):
                for c in range(1, ws.max_column + 1):
                    cell = ws.cell(r, c)
                    if cell.value is not None:
                        texts.append((f"{ws.title}!R{r}C{c}", str(cell.value)))
                    if cell.hyperlink is not None:
                        texts.append((f"{ws.title}!R{r}C{c}.link", str(cell.hyperlink.target)))

    findings: List[str] = []
    for loc, content in texts:
        for rule_name, pat in FORBIDDEN_AUDIT_PATTERNS.items():
            for m in pat.finditer(content):
                findings.append(f"[{rule_name}] {loc}: {m.group(0)!r}")
    return findings


def main() -> int:
    logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s", datefmt="%H:%M:%S")
    ap = argparse.ArgumentParser(description="Create PII-redacted .docx and .xlsx for advisor second opinion.")
    ap.add_argument("--docx", required=True, help="Input portfolio summary .docx path")
    ap.add_argument("--xlsx", default=DEFAULT_XLSX, help="Input latest statement .xlsx path")
    ap.add_argument("--outdir", default=DEFAULT_OUTDIR, help="Output folder for redacted shareable files")
    args = ap.parse_args()

    out_docx = os.path.join(args.outdir, "Portfolio_Summary_2020_2026_Redacted.docx")
    out_xlsx = os.path.join(args.outdir, "Latest_Statement_2026_11_Redacted.xlsx")

    redact_docx(args.docx, out_docx)
    redact_xlsx(args.xlsx, out_xlsx)

    leaks_docx = audit_file_for_leaks(out_docx)
    leaks_xlsx = audit_file_for_leaks(out_xlsx)

    logger.info("Redacted DOCX : %s (leaks=%d)", out_docx, len(leaks_docx))
    logger.info("Redacted XLSX : %s (leaks=%d)", out_xlsx, len(leaks_xlsx))

    if leaks_docx or leaks_xlsx:
        for item in (leaks_docx + leaks_xlsx)[:25]:
            logger.error("LEAK DETECTED -> %s", item)
        return 1
    logger.info("AUDIT PASSED: 0 personal or current-distributor identifiers detected.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
