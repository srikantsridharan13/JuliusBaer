"""
PDF Decryption & Opening Utilities
Inspired by ExpenseAnalysis/core/tabula_runner.py & filename_parser.py.
Discovers passwords from:
  1. Filename suffix (_password_<pwd>)
  2. Password text files in the statements folder (password_<pwd>.txt or password.txt)
  3. Empty password (permissions-only encryption)
  4. Cached working passwords across the folder
"""

import os
import re
import logging
from typing import List, Optional
import pypdf
import pdfplumber

logger = logging.getLogger("jb_extract.pdf_reader")


def discover_folder_passwords(folder: str) -> List[str]:
    """Discover candidate passwords from password_*.txt files and _password_* PDF filenames."""
    candidates: List[str] = []
    if not os.path.isdir(folder):
        return candidates

    for fname in sorted(os.listdir(folder)):
        fpath = os.path.join(folder, fname)
        if not os.path.isfile(fpath):
            continue
        lower = fname.lower()
        if lower.startswith("password") and lower.endswith(".txt"):
            # Extract from file contents first
            try:
                with open(fpath, "r", encoding="utf-8") as f:
                    content = f.read().strip()
                if content and content not in candidates:
                    candidates.append(content)
            except Exception as e:
                logger.warning(f"Could not read password file '{fname}': {e}")
            # Also check filename token password_<pwd>.txt
            m = re.match(r"password_([^.\s]+)\.txt$", fname, re.IGNORECASE)
            if m:
                tok = m.group(1).strip()
                if tok and tok not in candidates:
                    candidates.append(tok)
        elif lower.endswith(".pdf"):
            m = re.search(r"_password_([^.\s]+)", fname, re.IGNORECASE)
            if m:
                tok = m.group(1).strip()
                if tok and tok not in candidates:
                    candidates.append(tok)

    return candidates


def resolve_pdf_password(pdf_path: str, candidate_passwords: List[str]) -> tuple[bool, str]:
    """
    Check if PDF is encrypted and return (is_encrypted, working_password).
    Raises ValueError if encrypted and none of the candidate passwords unlock it.
    """
    reader = pypdf.PdfReader(pdf_path)
    if not reader.is_encrypted:
        return False, ""

    # Try filename-embedded password first if present
    fname = os.path.basename(pdf_path)
    m = re.search(r"_password_([^.\s]+)", fname, re.IGNORECASE)
    ordered = []
    if m:
        ordered.append(m.group(1).strip())
    ordered.append("")  # empty user password check
    for p in candidate_passwords:
        if p not in ordered:
            ordered.append(p)

    for pwd in ordered:
        try:
            res = reader.decrypt(pwd)
            if res in (1, 2):
                if pwd and pwd not in candidate_passwords:
                    candidate_passwords.insert(0, pwd)
                return True, pwd
        except Exception:
            continue

    raise ValueError(f"Could not decrypt '{fname}' with any discovered password.")


def open_decrypted_pdf(pdf_path: str, candidate_passwords: List[str]):
    """Open a PDF with pdfplumber using resolved password. Returns (pdfplumber.PDF, is_encrypted, password)."""
    is_enc, pwd = resolve_pdf_password(pdf_path, candidate_passwords)
    pdf = pdfplumber.open(pdf_path, password=pwd if is_enc else None)
    return pdf, is_enc, pwd
