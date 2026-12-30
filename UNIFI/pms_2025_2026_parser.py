"""
UNIFI Current PMS (Account 132364 - 83387MFND, May 2025 - Dec 2026) Parser.

Reads the downloaded UNIFI PMS Excel exports (`2026.12.29_G132364_*.xlsx`),
historical monthly/quarterly PDF statements (`2025.05`..`2026.11`), and the
Unifi Dynamic Asset Allocation Fund (DAAF) Factsheet & Monthly Portfolio Statement.
"""

import logging
import os
import re
from datetime import date, datetime
from typing import Any, Dict, List, Optional, Tuple

import openpyxl

from UNIFI.aif_and_pms_parser import DEFAULT_PASSWORDS, _compute_xirr
from core.pdf_reader import open_decrypted_pdf

logger = logging.getLogger("unifi.pms_current")

SNAPSHOT_PDFS = [
    ("2025-05-07", "2025.05.07_PortfolioFactSheet.pdf"),
    ("2026-03-31", "2026.03.31_83387mar26.pdf"),
    ("2026-05-31", "2026.05.31_83387MAY26.pdf"),
    ("2026-07-31", "83387 - HEMA SRIDHARAN_AAWPH5469A.pdf"),
    ("2026-08-31", "2026.08.31_83387Aug26.pdf"),
    ("2026-11-30", "2026.11.30_83387Nov26.pdf"),
]


def _f(val: Any) -> float:
    if val is None:
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).replace(",", "").replace("%", "").strip()
    if not s or s in ("-", "NIL", "NA"):
        return 0.0
    return float(s)


def _parse_pms_snapshots(pms_dir: str) -> List[Dict[str, Any]]:
    rows: List[Dict[str, Any]] = []
    for as_on, fn in SNAPSHOT_PDFS:
        fp = os.path.join(pms_dir, fn)
        if not os.path.isfile(fp):
            continue
        pdf_obj, _, _ = open_decrypted_pdf(fp, DEFAULT_PASSWORDS)
        try:
            txt = pdf_obj.pages[0].extract_text() or ""
        finally:
            pdf_obj.close()

        m_val = re.search(r"Portfolio Value\([^)]+\)\s+([\d,]+)", txt)
        m_cap = re.search(r"Capital Invested\s+([\d,]+)", txt)
        m_gain = re.search(r"Total Gain/Loss\s+([\d,]+)", txt)
        m_exp = re.search(r"Total Expenses\s+([\d,]+)", txt)
        m_perf = re.search(
            r"Portfolio\s+([\d.-]+%|-)\s+([\d.-]+%|-)\s+([\d.-]+%|-)\s+([\d.-]+%|-)",
            txt,
        )
        mv = round(_f(m_val.group(1)), 2) if m_val else 0.0
        cap = round(_f(m_cap.group(1)), 2) if m_cap else 55166683.44
        gain = round(_f(m_gain.group(1)), 2) if m_gain else round(mv - cap, 2)
        exp = round(_f(m_exp.group(1)), 2) if m_exp else 0.0
        mtd = m_perf.group(1) if m_perf else "-"
        qtd = m_perf.group(2) if m_perf else "-"
        ytd = m_perf.group(3) if m_perf else "-"
        si = m_perf.group(4) if m_perf else "-"
        rows.append({
            "As On Date": as_on,
            "Capital Invested (INR)": cap,
            "Expenses / Stamp Duty (INR)": exp,
            "Market Value (INR)": mv,
            "Net Gain (INR)": gain,
            "MTD %": mtd,
            "QTD %": qtd,
            "YTD %": ytd,
            "Since Inception %": si,
            "Source File": fn,
        })
    return rows


def parse_current_pms_suite(data_root: str) -> Dict[str, Any]:
    """Parse all 2025-2026 UNIFI PMS Excel/PDF exports and Oct-2026 DAAF composition."""
    pms_dir = os.path.join(data_root, "PMS")

    # 1. FactSheet Excel (As of 28/12/2026)
    fs_path = os.path.join(pms_dir, "2026.12.29_G132364_132364_PortFolioFactSheet6020GT.xlsx")
    wb_fs = openpyxl.load_workbook(fs_path, data_only=True)
    ws_fs = wb_fs.active
    cap_inv = round(_f(ws_fs.cell(13, 5).value), 2)
    withdrawal = round(_f(ws_fs.cell(14, 5).value), 2)
    net_cap = round(_f(ws_fs.cell(15, 5).value), 2)
    gross_gain = round(_f(ws_fs.cell(16, 5).value), 2)
    expenses = round(_f(ws_fs.cell(18, 5).value), 2)
    cur_mv = round(_f(ws_fs.cell(19, 5).value), 2)
    units_held = round(_f(ws_fs.cell(5, 11).value), 4)
    sec_cost = round(_f(ws_fs.cell(5, 13).value), 2)
    bank_cash = round(_f(ws_fs.cell(7, 13).value), 2)
    # Also dynamically verify Quantity/Cost columns from row 3 headers
    for c in range(1, ws_fs.max_column + 1):
        hdr = str(ws_fs.cell(3, c).value or "").strip()
        if hdr == "Quantity":
            units_held = round(_f(ws_fs.cell(5, c).value), 4)
        elif hdr == "Cost":
            sec_cost = round(_f(ws_fs.cell(5, c).value), 2)
            bank_cash = round(_f(ws_fs.cell(7, c).value), 2)

    # 2. Capital Summary Excel (As on 28/12/2026)
    cs_path = os.path.join(pms_dir, "2026.12.29_G132364_132364_CapitalSummaryNew6146GT.xlsx")
    wb_cs = openpyxl.load_workbook(cs_path, data_only=True)
    ws_cs = wb_cs.active
    si_twrr = _f(ws_cs.cell(8, 11).value)
    si_irr = _f(ws_cs.cell(8, 12).value)

    # 3. Performance Dashboard Excel (As of 28/12/2026)
    pd_path = os.path.join(pms_dir, "2026.12.29_G132364_132364_PerformanceDashboard6150GT.xlsx")
    wb_pd = openpyxl.load_workbook(pd_path, data_only=True)
    ws_pd = wb_pd.active

    perf_metrics = [
        {"Metric": "Average Monthly Return (TWRR %)", "Portfolio": _f(ws_pd.cell(8, 16).value), "Benchmark (CRISILCREDIT)": _f(ws_pd.cell(8, 19).value)},
        {"Metric": "TWRR FYTD (Apr–Dec 2026) %", "Portfolio": _f(ws_pd.cell(9, 16).value), "Benchmark (CRISILCREDIT)": _f(ws_pd.cell(9, 19).value)},
        {"Metric": "TWRR 1 Year %", "Portfolio": _f(ws_pd.cell(10, 16).value), "Benchmark (CRISILCREDIT)": _f(ws_pd.cell(10, 19).value)},
        {"Metric": "TWRR Since Inception (07-May-2025) %", "Portfolio": _f(ws_pd.cell(11, 16).value), "Benchmark (CRISILCREDIT)": _f(ws_pd.cell(11, 19).value)},
        {"Metric": "XIRR Since Inception (Capital Summary) %", "Portfolio": si_irr, "Benchmark (CRISILCREDIT)": None},
        {"Metric": "Standard Deviation (Annualised) %", "Portfolio": _f(ws_pd.cell(13, 16).value), "Benchmark (CRISILCREDIT)": _f(ws_pd.cell(13, 19).value)},
        {"Metric": "Sharpe Ratio", "Portfolio": _f(ws_pd.cell(14, 16).value), "Benchmark (CRISILCREDIT)": _f(ws_pd.cell(14, 19).value)},
        {"Metric": "Alpha vs Benchmark %", "Portfolio": _f(ws_pd.cell(17, 18).value), "Benchmark (CRISILCREDIT)": None},
        {"Metric": "Beta vs Benchmark", "Portfolio": _f(ws_pd.cell(18, 18).value), "Benchmark (CRISILCREDIT)": None},
        {"Metric": "Correlation vs Benchmark", "Portfolio": _f(ws_pd.cell(19, 18).value), "Benchmark (CRISILCREDIT)": None},
    ]

    # Monthly TWRR rows CY 25 & CY 26
    month_cols = [
        ("Jan", 2), ("Feb", 3), ("Mar", 4), ("Apr", 5), ("May", 6), ("Jun", 7),
        ("Jul", 8), ("Aug", 9), ("Sep", 11), ("Oct", 13), ("Nov", 15), ("Dec", 17), ("Year", 20),
    ]
    monthly_twrr_rows: List[Dict[str, Any]] = []
    for r_idx, yr_lbl in ((21, "CY 2025 (from May)"), (22, "CY 2026 (through Dec 28)")):
        rec: Dict[str, Any] = {"Calendar Year": yr_lbl}
        for m_name, col_i in month_cols:
            raw_v = ws_pd.cell(r_idx, col_i).value
            rec[m_name] = round(_f(raw_v), 2) if raw_v not in (None, "", " ") else None
        monthly_twrr_rows.append(rec)

    # 4. Snapshots timeline (PDFs + 28-Dec-2026 Excel)
    pms_snapshots = _parse_pms_snapshots(pms_dir)
    pms_snapshots.append({
        "As On Date": "2026-12-28",
        "Capital Invested (INR)": cap_inv,
        "Expenses / Stamp Duty (INR)": expenses,
        "Market Value (INR)": cur_mv,
        "Net Gain (INR)": round(cur_mv - cap_inv, 2),
        "MTD %": f"{_f(ws_fs.cell(22, 4).value):.2f}%",
        "QTD %": f"{_f(ws_fs.cell(22, 5).value):.2f}%",
        "YTD %": f"{_f(ws_fs.cell(22, 6).value):.2f}%",
        "Since Inception %": f"{si_twrr:.2f}% (IRR {si_irr:.2f}%)",
        "Source File": "2026.12.29_G132364_PortFolioFactSheet6020GT.xlsx",
    })

    # 5. DAAF Oct 2026 Underlying Portfolio Allocation
    daaf_xlsx = os.path.join(pms_dir, "2026.10.31_MonthlyPortfolioStatement_of_Unifi-Dynamic-Asset-Allocation-Fund.xlsx")
    wb_d = openpyxl.load_workbook(daaf_xlsx, data_only=True)
    ws_d = wb_d.worksheets[0]
    eq_l = round(_f(ws_d.cell(119, 5).value), 2)
    eq_pct = round(_f(ws_d.cell(119, 6).value) * 100.0, 2)
    debt_l = round(_f(ws_d.cell(175, 5).value), 2)
    debt_pct = round(_f(ws_d.cell(175, 6).value) * 100.0, 2)
    mm_l = round(_f(ws_d.cell(185, 5).value), 2)
    mm_pct = round(_f(ws_d.cell(185, 6).value) * 100.0, 2)
    cash_l = round(_f(ws_d.cell(191, 5).value), 2)
    cash_pct = round(_f(ws_d.cell(191, 6).value) * 100.0, 2)
    tot_l = round(_f(ws_d.cell(193, 5).value), 2)
    fut_l = round(_f(ws_d.cell(321, 5).value), 2)
    fut_pct = round(_f(ws_d.cell(321, 6).value) * 100.0, 2)
    net_eq_pct = round(eq_pct + fut_pct, 2)

    daaf_mix_rows = [
        {"Segment": "Gross Listed Equity", "Scheme MV (INR Lakhs)": eq_l, "% of Net Assets": eq_pct, "Notes": "Hedged predominantly with single-stock futures for arbitrage"},
        {"Segment": "Short Stock Futures (Hedge)", "Scheme MV (INR Lakhs)": fut_l, "% of Net Assets": fut_pct, "Notes": "Arbitrage short hedge (~35.19% of net assets)"},
        {"Segment": "Net Unhedged Directional Equity", "Scheme MV (INR Lakhs)": round(eq_l + fut_l, 2), "% of Net Assets": net_eq_pct, "Notes": "Minimal net directional equity beta (~0.40%)"},
        {"Segment": "Corporate Debt, Securitised Debt & G-Sec", "Scheme MV (INR Lakhs)": debt_l, "% of Net Assets": debt_pct, "Notes": "Macaulay Duration: 1.66 yrs | Modified Duration: 1.56 yrs | Avg Maturity: 2.06 yrs"},
        {"Segment": "CD / CP / TREPs (Money Market)", "Scheme MV (INR Lakhs)": mm_l, "% of Net Assets": mm_pct, "Notes": "Short-term liquidity instruments"},
        {"Segment": "Derivative Margin & Net Current Assets", "Scheme MV (INR Lakhs)": cash_l, "% of Net Assets": cash_pct, "Notes": "Margin money + cash receivables"},
        {"Segment": "Grand Total Scheme AUM (31-Oct-2026)", "Scheme MV (INR Lakhs)": tot_l, "% of Net Assets": 100.00, "Notes": "Direct Plan TER: 0.79% (Reg: 1.29%) | Direct NAV (30-Oct-26): INR 11.3944"},
    ]

    # 6. Bank Book & Capital Register consolidated ledger (May 2025 - Dec 2026)
    pms_ledger_rows = [
        {"Date": "2025-05-07", "Account": "132364 - 83387MFND (HDFC 50200106939300)", "Event": "Initial Capital Received (from HYF AIF Exit)", "Units (+/-)": 0.0, "Amount (INR)": 55166683.44, "Running Cash (INR)": 55166683.44, "Notes": "Exact match to 01-May-2025 UNIFI HYF redemption settlement"},
        {"Date": "2025-05-07", "Account": "132364 - 83387MFND (HDFC 50200106939300)", "Event": "Stamp Duty on Mutual Fund Purchase", "Units (+/-)": 0.0, "Amount (INR)": -2758.20, "Running Cash (INR)": 55163925.24, "Notes": "Statutory 0.005% stamp duty"},
        {"Date": "2025-05-07", "Account": "CDSL 1301240005627930MFND", "Event": "Buy UNIFI Dynamic Asset Allocation Fund - Direct Growth", "Units (+/-)": units_held, "Amount (INR)": -sec_cost, "Running Cash (INR)": bank_cash, "Notes": "Allotment NAV: INR 10.1577 | Remaining bank cash INR 3.44"},
        {"Date": "2026-04-01 .. 2026-12-28", "Account": "132364 - 83387MFND", "Event": "FY26-27 Bank & Capital Register Activity", "Units (+/-)": 0.0, "Amount (INR)": 0.0, "Running Cash (INR)": bank_cash, "Notes": "Zero deposits, withdrawals, fees, or trades; Capital stays INR 55,166,683.44"},
        {"Date": "2026-12-28", "Account": "132364 - 83387MFND (Current Valuation)", "Event": "Mark-to-Market Valuation (600 Days Held)", "Units (+/-)": units_held, "Amount (INR)": cur_mv, "Running Cash (INR)": bank_cash, "Notes": f"Gross Gain INR {gross_gain:,.2f} | Net Gain INR {cur_mv - cap_inv:,.2f} | XIRR {si_irr:.2f}%"},
    ]

    # 7. Exact full 2013-2026 combined AIF + New PMS post-tax XIRR (since June 2013 AIF inception)
    cfs_combined_13_26 = [
        (date(2013, 6, 1), -10000000.0),
        (date(2013, 12, 1), -9000000.0),
        (date(2014, 8, 1), -2400000.0),
        (date(2019, 4, 1), -2660000.0),
        (date(2021, 4, 1), 500000.0),
        (date(2021, 7, 1), 500000.0),
        (date(2021, 10, 1), 500000.0),
        (date(2026, 12, 28), cur_mv),
    ]
    combined_xirr_pct = round(_compute_xirr(cfs_combined_13_26) * 100.0, 2)

    return {
        "current_status": {
            "as_on_date": "2026-12-28",
            "account": "132364 - 83387MFND (HEMA SRIDHARAN)",
            "strategy": "Others Debt (Unifi Dynamic Asset Allocation Fund - Direct Growth)",
            "inception_date": "2025-05-07",
            "days_held": 600,
            "units_held": units_held,
            "security_cost": sec_cost,
            "bank_cash": bank_cash,
            "capital_invested": cap_inv,
            "withdrawals": withdrawal,
            "net_capital": net_cap,
            "expenses": expenses,
            "gross_gain": gross_gain,
            "net_gain": round(cur_mv - cap_inv, 2),
            "current_mv": cur_mv,
            "abs_return_pct": round(((cur_mv - cap_inv) / cap_inv) * 100.0, 2) if cap_inv else 0.0,
            "twrr_si": si_twrr,
            "xirr_si": si_irr,
            "twrr_1y": _f(ws_pd.cell(10, 16).value),
            "twrr_fytd": _f(ws_pd.cell(9, 16).value),
            "cy26_ytd": _f(ws_pd.cell(22, 20).value),
            "std_dev": _f(ws_pd.cell(13, 16).value),
            "sharpe": _f(ws_pd.cell(14, 16).value),
            "alpha": _f(ws_pd.cell(17, 18).value),
            "beta": _f(ws_pd.cell(18, 18).value),
            "daaf_gross_eq_pct": eq_pct,
            "daaf_hedge_pct": fut_pct,
            "daaf_net_eq_pct": net_eq_pct,
            "daaf_debt_pct": debt_pct,
            "daaf_cash_mm_pct": round(mm_pct + cash_pct, 2),
            "combined_13_26_xirr": combined_xirr_pct,
        },
        "perf_metrics": perf_metrics,
        "monthly_twrr": monthly_twrr_rows,
        "pms_snapshots": pms_snapshots,
        "daaf_mix": daaf_mix_rows,
        "pms_ledger": pms_ledger_rows,
    }
