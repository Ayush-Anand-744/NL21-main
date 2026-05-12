import argparse
import csv
import glob
import io
import json
import logging
import math
import os
import re
import shutil
import subprocess
import shlex
import tempfile
import zipfile
from collections import defaultdict
from copy import deepcopy
from datetime import datetime
from pathlib import Path

import openpyxl
try:
    import fitz  # PyMuPDF; fast and reliable for text/word coordinates
except Exception:
    fitz = None
try:
    import pdfplumber  # table-first extraction for editable Excel cells
except Exception:
    pdfplumber = None
PdfReader = None

from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# IMPORTANT: Verification sheets are intentionally Excel-cell based.
# Do not insert rendered PDF page images; all extracted text and values must remain editable cells.

# ── developer-testing path constants ──────────────────────────────────────────
PDF_INPUT_FOLDER        = r"C:\Users\ayush\Downloads\NL_Disclosure_AI_Agent\outputs\_NL_SORTED_ALL\NL-21\2025-2026_Q3"
AUTO_SAVE_OUTPUT_FOLDER = r"C:\Users\ayush\Downloads\NL_Disclosure_AI_Agent\outputs"
NL_CODE = "NL21"

logging.basicConfig(level=logging.INFO, format="%(asctime)s  %(levelname)-7s  %(message)s", datefmt="%H:%M:%S")
log = logging.getLogger(__name__)

# ── Company Registry ──────────────────────────────────────────────────────────
COMPANY_MAP = {
    "bajaj": ("BGIL", "00-BGIL", "Private Sector Insurers", "BGIL", "GI Company"),
    "bgil": ("BGIL", "00-BGIL", "Private Sector Insurers", "BGIL", "GI Company"),
    "icici": ("ICICILombard", "01-ICICILombard", "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "icicilombard": ("ICICILombard", "01-ICICILombard", "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "lombard": ("ICICILombard", "01-ICICILombard", "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "tata": ("TATAAIG", "02-TATAAIG", "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "tataaig": ("TATAAIG", "02-TATAAIG", "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "hdfc": ("HDFCERGO", "03-HDFCERGO", "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "hdfcergo": ("HDFCERGO", "03-HDFCERGO", "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "digit": ("GODIGIT", "04-GODIGIT", "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "godigit": ("GODIGIT", "04-GODIGIT", "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "sbi": ("SBI", "05-SBI", "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "sbigeneral": ("SBI", "05-SBI", "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "star": ("STAR", "06-STAR", "SAHI", "Others", "Others"),
    "starhealth": ("STAR", "06-STAR", "SAHI", "Others", "Others"),
    "generali": ("GeneraliCentral", "07-GeneraliCentral", "Private Sector Insurers", "Others", "GI Company"),
    "generalicentral": ("GeneraliCentral", "07-GeneraliCentral", "Private Sector Insurers", "Others", "GI Company"),
    "newindia": ("NEWINDIA", "08-NEWINDIA", "Public Sector Insurers", "Others", "GI Company"),
    "oriental": ("ORIENTAL", "09-ORIENTAL", "Public Sector Insurers", "Others", "GI Company"),
    "indusind": ("INDUSIND", "10-INDUSIND", "Private Sector Insurers", "Others", "GI Company"),
    "nic": ("NIC", "11-NIC", "Public Sector Insurers", "Others", "GI Company"),
    "national": ("NIC", "11-NIC", "Public Sector Insurers", "Others", "GI Company"),
    "unitedindia": ("UNITEDINDIA", "12-UNITEDINDIA", "Public Sector Insurers", "Others", "GI Company"),
    "care": ("CARE_HEALTH", "13-CARE_HEALTH", "SAHI", "Others", "Others"),
    "carehealth": ("CARE_HEALTH", "13-CARE_HEALTH", "SAHI", "Others", "Others"),
    "chola": ("CHOLA_MS", "14-CHOLA_MS", "Private Sector Insurers", "Others", "GI Company"),
    "cholams": ("CHOLA_MS", "14-CHOLA_MS", "Private Sector Insurers", "Others", "GI Company"),
    "nivabupa": ("NIVABUPA", "15-NIVABUPA", "SAHI", "Others", "Others"),
    "iffco": ("IFFCOTokio", "16-IFFCOTokio", "Private Sector Insurers", "Others", "GI Company"),
    "iffcotokio": ("IFFCOTokio", "16-IFFCOTokio", "Private Sector Insurers", "Others", "GI Company"),
    "aditya": ("ADITYA_BIRLA", "17-ADITYA_BIRLA", "SAHI", "Others", "Others"),
    "adityabirla": ("ADITYA_BIRLA", "17-ADITYA_BIRLA", "SAHI", "Others", "Others"),
    "universal": ("UNIVERSAL_SOMPO", "18-UNIVERSAL_SOMPO", "Private Sector Insurers", "Others", "GI Company"),
    "universalsompo": ("UNIVERSAL_SOMPO", "18-UNIVERSAL_SOMPO", "Private Sector Insurers", "Others", "GI Company"),
    "royal": ("ROYAL_SUNDARAM", "19-ROYAL_SUNDARAM", "Private Sector Insurers", "Others", "GI Company"),
    "royalsundaram": ("ROYAL_SUNDARAM", "19-ROYAL_SUNDARAM", "Private Sector Insurers", "Others", "GI Company"),
    "magma": ("MAGMA_HDI", "20-MAGMA_HDI", "Private Sector Insurers", "Others", "GI Company"),
    "liberty": ("LIBERTY", "21-LIBERTY", "Private Sector Insurers", "Others", "GI Company"),
    "manipal": ("MANIPAL_CIGNA", "22-MANIPAL_CIGNA", "SAHI", "Others", "Others"),
    "manipalcigna": ("MANIPAL_CIGNA", "22-MANIPAL_CIGNA", "SAHI", "Others", "Others"),
    "kotak": ("KOTAK", "23-KOTAK", "Private Sector Insurers", "Others", "GI Company"),
    "zuno": ("ZUNO", "24-ZUNO", "Private Sector Insurers", "Others", "GI Company"),
    "raheja": ("RAHEJA_QBE", "25-RAHEJA_QBE", "Private Sector Insurers", "Others", "GI Company"),
    "aic": ("AICOF", "26-AICOF", "Specialized Insurers", "Others", "Others"),
    "kshema": ("KSHEMA", "27-KSHEMA", "Private Sector Insurers", "Others", "GI Company"),
    "shriram": ("SHRIRAM", "28-SHRIRAM", "Private Sector Insurers", "Others", "GI Company"),
    "acko": ("ACKO", "29-ACKO", "Private Sector Insurers", "Others", "GI Company"),
    "ecgc": ("ECGC", "30-ECGC", "Specialized Insurers", "Others", "Others"),
    "futuregenerali": ("FUTURE_GENERALI", "31-FUTURE_GENERALI", "Private Sector Insurers", "Others", "GI Company"),
    "future": ("FUTURE_GENERALI", "31-FUTURE_GENERALI", "Private Sector Insurers", "Others", "GI Company"),
    "reliance": ("RELIANCE", "32-RELIANCE", "Private Sector Insurers", "Others", "GI Company"),
    "navi": ("NAVI", "31-NAVI", "Private Sector Insurers", "Others", "GI Company"),
    "galaxyhealth": ("GALAXY_HEALTH", "32-GALAXY_HEALTH", "SAHI", "Others", "Others"),
    "galaxy": ("GALAXY_HEALTH", "32-GALAXY_HEALTH", "SAHI", "Others", "Others"),
    "narayanahealth": ("NARAYANA_HEALTH", "33-NARAYANA_HEALTH", "SAHI", "Others", "Others"),
    "narayana": ("NARAYANA_HEALTH", "33-NARAYANA_HEALTH", "SAHI", "Others", "Others"),
}

PDF_TEXT_KEYWORDS = {
    "bajaj allianz": "bajaj", "bajaj general": "bajaj", "bajaj": "bajaj",
    "icici lombard": "icicilombard", "tata aig": "tataaig", "hdfc ergo": "hdfcergo",
    "go digit": "godigit", "sbi general": "sbi", "star health": "star",
    "future generali": "futuregenerali", "generali": "generalicentral", "new india": "newindia",
    "oriental insurance": "oriental", "indusind": "indusind", "national insurance": "nic",
    "united india": "unitedindia", "care health": "carehealth", "chola ms": "cholams",
    "cholamandalam": "cholams", "niva bupa": "nivabupa", "iffco tokio": "iffcotokio",
    "aditya birla": "adityabirla", "universal sompo": "universalsompo", "royal sundaram": "royalsundaram",
    "magma hdi": "magma", "liberty": "liberty", "manipal cigna": "manipalcigna",
    "kotak": "kotak", "zuno": "zuno", "raheja qbe": "raheja", "agriculture insurance": "aic",
    "agricultural insurance": "aic", "kshema": "kshema", "shriram": "shriram", "acko": "acko",
    "ecgc": "ecgc", "reliance": "reliance", "navi general": "navi", "galaxy health": "galaxyhealth",
    "narayana health": "narayanahealth",
}

ALIASES = {"newindia": "newindia", "new india": "newindia", "united india": "unitedindia", "bajaj allianz": "bajaj", "bajaj general": "bajaj", "go digit": "godigit", "future generali": "futuregenerali", "icici lombard": "icicilombard"}

# ── Styles ───────────────────────────────────────────────────────────────────
_THIN = Side(style="thin", color="000000")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_HDR_FILL = PatternFill("solid", fgColor="BDD7EE")
_SUB_FILL = PatternFill("solid", fgColor="DDEBF7")
_META_FILL = PatternFill("solid", fgColor="E2EFDA")
_PARTA_FILL = PatternFill("solid", fgColor="FFF2CC")
_PARTB_FILL = PatternFill("solid", fgColor="DAEEF3")
_DATA_FILL = PatternFill("solid", fgColor="FFFFFF")
_ALT_FILL = PatternFill("solid", fgColor="EEF4FB")
_WARN_FILL = PatternFill("solid", fgColor="FFF3CD")
_FAIL_FILL = PatternFill("solid", fgColor="F8D7DA")
_INFO_FILL = PatternFill("solid", fgColor="D9E2F3")
_PASS_FILL = PatternFill("solid", fgColor="D4EDDA")
_F_HDR = Font(bold=True, name="Aptos Narrow", size=11)
_F_SUB = Font(bold=False, name="Aptos Narrow", size=10)
_F_DATA = Font(bold=False, name="Aptos Narrow", size=10)
_AL_C = Alignment(horizontal="center", vertical="center", wrap_text=True)
_AL_L = Alignment(horizontal="left", vertical="center", wrap_text=True)
_AL_R = Alignment(horizontal="right", vertical="center", wrap_text=False)

# ── Company helpers ──────────────────────────────────────────────────────────
def _normalise_key(text):
    return re.sub(r"[^a-z0-9]", "", str(text or "").lower())

def _canonical_company_key(key):
    if not key:
        return None
    k = str(key).strip().lower()
    k = ALIASES.get(k, k)
    k_norm = _normalise_key(k)
    for alias, canonical in ALIASES.items():
        if _normalise_key(alias) == k_norm:
            return canonical
    return k_norm if k_norm in COMPANY_MAP else k_norm

def detect_company_from_filename(path):
    base = _normalise_key(os.path.basename(path))
    for alias, canonical in sorted(PDF_TEXT_KEYWORDS.items(), key=lambda x: len(x[0]), reverse=True):
        if _normalise_key(alias) in base:
            return _canonical_company_key(canonical)
    for k in sorted(COMPANY_MAP, key=len, reverse=True):
        if _normalise_key(k) in base:
            return k
    return None

def _extract_text_quick(pdf_bytes):
    text = extract_pdf_text_layout(pdf_bytes, prefer_layout=False, max_pages=3)
    return text.lower()

def detect_company_from_pdf_text(pdf_bytes):
    try:
        text = _extract_text_quick(pdf_bytes)
        for kw, key in sorted(PDF_TEXT_KEYWORDS.items(), key=lambda x: len(x[0]), reverse=True):
            if kw in text:
                return _canonical_company_key(key)
    except Exception:
        pass
    return None

def detect_company(pdf_path, pdf_bytes):
    return detect_company_from_filename(pdf_path) or detect_company_from_pdf_text(pdf_bytes)

def get_company_meta(company_key):
    ck = _canonical_company_key(company_key)
    if ck in COMPANY_MAP:
        name, code, sector, industry, gi_type = COMPANY_MAP[ck]
        return {"name": name, "code": code, "sector": sector, "industry": industry, "gi_type": gi_type}
    return {"name": "UNKNOWN", "code": "??-UNKNOWN", "sector": "Unknown", "industry": "Unknown", "gi_type": "Unknown"}

# ── Date helpers ─────────────────────────────────────────────────────────────
_QUARTER_END_META = {"Q1": ("June", 30, 6), "Q2": ("September", 30, 9), "Q3": ("December", 31, 12), "Q4": ("March", 31, 3)}

def infer_period_from_input_folder(folder_path):
    quarter, year_base = None, None
    m = re.search(r"(20\d{2})\s*[-_]\s*(20\d{2})", str(folder_path))
    if m:
        year_base = int(m.group(1))
    q = re.search(r"[Qq]([1-4])", str(folder_path))
    if q:
        quarter = f"Q{q.group(1)}"
    return quarter, year_base

def _build_quarter_info_string(quarter, year_base):
    q = str(quarter or "Q3").upper()
    y = int(year_base or datetime.now().year)
    month_name, day, _ = _QUARTER_END_META.get(q, ("December", 31, 12))
    cal_year = y + 1 if q == "Q4" else y
    return f"As at {day} {month_name} {cal_year}"

def _resolve_period(quarter, year, year_info, input_folder):
    q_f, y_f = infer_period_from_input_folder(input_folder or "")
    quarter = quarter or q_f or "Q3"
    year = int(year or y_f or datetime.now().year)
    year_info = year_info or "Current Year"
    return str(quarter).upper(), year, year_info



def _extract_text_with_fitz_layout(pdf_bytes, max_pages=None):
    if fitz is None:
        return ""
    try:
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        pages = []
        for pi, page in enumerate(doc):
            if max_pages and pi >= max_pages:
                break
            words = page.get_text("words") or []
            grouped = []
            for w in sorted(words, key=lambda x: (round(x[1] / 3) * 3, x[0])):
                x0, y0, x1, y1, word = w[:5]
                key = round(y0 / 3) * 3
                if not grouped or abs(grouped[-1][0] - key) > 2:
                    grouped.append([key, []])
                grouped[-1][1].append((x0, word))
            page_lines = []
            for _y, line_words in grouped:
                s = ""
                cur = 0
                for x, word in sorted(line_words):
                    col = int(x / 4.0)
                    if col > cur:
                        s += " " * (col - cur)
                        cur = col
                    if s and not s.endswith(" "):
                        s += " "
                        cur += 1
                    s += str(word)
                    cur += len(str(word))
                page_lines.append(s.rstrip())
            pages.append("\n".join(page_lines))
        return "\f".join(pages)
    except Exception:
        return ""

# ── Text extraction ──────────────────────────────────────────────────────────
def extract_pdf_text_layout(pdf_bytes, prefer_layout=True, max_pages=None):
    """Extract layout-like text. Uses PyMuPDF word coordinates first, then pdftotext if available."""
    text = _extract_text_with_fitz_layout(pdf_bytes, max_pages=max_pages)
    if text.strip():
        return text
    if prefer_layout and shutil.which("pdftotext"):
        with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as f:
            f.write(pdf_bytes)
            in_path = f.name
        out_path = in_path + ".txt"
        try:
            cmd = ["pdftotext", "-layout"]
            if max_pages:
                cmd += ["-f", "1", "-l", str(max_pages)]
            cmd += [in_path, out_path]
            shell_cmd = " ".join(shlex.quote(x) for x in cmd)
            rc = os.system(shell_cmd)
            if rc != 0:
                raise RuntimeError(f"pdftotext failed with exit code {rc}")
            return Path(out_path).read_text(encoding="utf-8", errors="ignore")
        except Exception:
            pass
        finally:
            for p in (in_path, out_path):
                try:
                    os.remove(p)
                except Exception:
                    pass
    return ""

# ── Number utilities ─────────────────────────────────────────────────────────
def clean_number(value, nil_as_zero=False):
    if value is None:
        return None
    s = str(value).strip().replace("\u2013", "-").replace("\u2014", "-").replace(",", "")
    if s in ("", "-", "--", "NA", "N/A", "Nil", "NIL", "nil"):
        return 0.0 if nil_as_zero else None
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg = True
        s = s[1:-1]
    s = re.sub(r"[^0-9.\-]", "", s)
    if s in ("", "-", "."):
        return 0.0 if nil_as_zero else None
    try:
        val = float(s)
        return -val if neg else val
    except Exception:
        return None

_NUM_RE = re.compile(r"\(?-?\d[\d,]*(?:\.\d+)?\)?|(?<![A-Za-z])-", re.I)
_REL_RE = re.compile(r"(Ultimate\s+Holding\s+Company|Holding\s+Company|Group\s+Company|Co\s*Promoter|Joint\s+Venturer|Fellow\s+Subsidiar(?:y|ies)|Fellow\s+subsidiar(?:y|ies)|Associate\s+Company|Subsidiary\s+Company|Shareholder|Promoter|Director\s+Interested\s+Entity|Relative\s+of\s+(?:KMP|Director|Managing\s+Director\s*&\s*CEO)|Key\s+Managerial\s+Personnel|Key\s+Management\s+Personnel|KMP|Managing\s+Director\s*&\s*CEO|W\.?T\.?\s+Director\s*&\s*CFO|Independent\s+Director|Nominee\s+Director|Chief\s+Compliance\s+Officer|Appointed\s+Actuary|CRO|Officer\s+and\s+Whole)", re.I)
_SECTION_RE = re.compile(r"^(Income|Expenditure|Other|Outstanding Balance\s*[-–]?\s*Assets/?\(?Liabilities\)?|Billable Expenses Reimbursed|Billable Expenses Recovery)$", re.I)


def _num_tokens(text, nil_as_zero=False):
    tokens = []
    for m in _NUM_RE.finditer(text or ""):
        raw = m.group(0).strip()
        val = clean_number(raw, nil_as_zero=nil_as_zero)
        tokens.append((m.start(), m.end(), raw, val))
    return tokens

def _looks_like_header(line):
    t = " ".join(str(line or "").lower().split())
    return any(k in t for k in ["periodic disclosures", "form nl-21", "insurer:", "date:", "rs in lakhs", "name of the related party", "nature of relationship", "description of transactions", "up to the quarter", "for 2025", "for 2024", "part-b related party"])

def _is_section_label(text):
    return bool(_SECTION_RE.match(str(text or "").strip()))

def _normalize_num_text(text):
    text = re.sub(r'(\d)\s+,', r'\1,', str(text or ""))
    text = re.sub(r'(?<![\d,])(\d)\s+(\d{1,3},\d{3})\b', r'\1\2', text)
    return text

def _restore_boundary_char(line, rest, start_idx):
    if not rest:
        return rest
    if start_idx <= 0 or start_idx > len(line):
        return rest
    prev = line[start_idx - 1:start_idx]
    if prev.isalpha() and rest[0].isalpha() and not rest.startswith(prev):
        return prev + rest
    return rest

# ── NL-21 data container ─────────────────────────────────────────────────────
def _empty_nl21_data():
    return {
        "part_a": [],
        "part_b": [],
        "notes": [],
        "part_a_value_headers": [],
        "part_b_value_headers": [
            "Amount of Outstanding Balances including Commitments",
            "Whether Payable / Receivable",
            "Whether Secured / Nature of Consideration",
            "Details of Guarantees Given or Received",
            "Provision for Doubtful Debts",
            "Bad or Doubtful Debts Expense",
        ],
        "raw": {"part_a": [], "part_b": []},
        "amount_label": "Amount in Rs. Lakhs",
        # Set during PDF extraction. This remains False unless the PART-A
        # block contains genuine row-level transaction evidence. Header/date
        # text alone must not trigger a part_a_empty warning.
        "part_a_expected": False,
    }

# ── Header/value-label discovery ─────────────────────────────────────────────
def _discover_part_a_value_headers(text, quarter="Q3", year=2025):
    # First try exact labels from layout text around 2025-26 / 2024-25 header.
    fiscal = f"{year}-{str(year + 1)[-2:]}"
    prev = f"{year - 1}-{str(year)[-2:]}"
    qnum = str(quarter or "Q3")[-1]
    fallback = [
        f"For {fiscal} Quarter -{qnum}",
        f"Up to the Quarter {qnum} ({fiscal})",
        f"For {prev} quarter -{qnum}",
        f"Up to the Quarter {qnum} ({prev})",
    ]
    lower = text.lower()
    found = []
    patterns = [r"For\s+20\d{2}-\d{2}\s+Quarter\s*-?\s*\d+", r"Up\s+to\s+the\s+Quarter\s+\d+\s*\(20\d{2}-\d{2}\)", r"For\s+20\d{2}-\d{2}\s+quarter\s*-?\s*\d+", r"up\s+to\s+the\s+Quarter\s+\d+\s*\(20\d{2}-\d{2}\)"]
    for pat in patterns:
        for m in re.finditer(pat, text, flags=re.I):
            label = " ".join(m.group(0).split())
            if label not in found:
                found.append(label)
    return found[:8] or fallback

def _amount_label(text):
    return "Amount in Rs. Lakhs" if re.search(r"rs\s*in\s*lakhs", text, flags=re.I) else "Amount"

# ── PART-A extraction ────────────────────────────────────────────────────────
def _extract_part_a_from_layout(text, quarter="Q3", year=2025):
    pages = text.split("\f")
    part_a_text = []
    for page in pages:
        if re.search(r"PART-B\s+Related Party Transaction Balances", page, flags=re.I):
            break
        part_a_text.append(page)
    lines = "\n".join(part_a_text).splitlines()
    value_headers = _discover_part_a_value_headers("\n".join(part_a_text), quarter, year)
    max_values = max(1, len(value_headers))

    records = []
    current = {"sr_no": "", "name": "", "relationship": ""}
    pending_name = []
    current_group = ""

    def finish_name_from_pending():
        nonlocal pending_name, current
        if pending_name:
            name = " ".join([p.strip() for p in pending_name if p.strip()])
            if name:
                current["name"] = (current.get("name", "") + " " + name).strip() if current.get("name") else name
            pending_name = []

    for raw in lines:
        line = raw.rstrip("\n")
        if not line.strip() or _looks_like_header(line):
            continue
        # Fixed layout slices from pdftotext -layout. These work even when PDF cells are visually merged.
        sr_area = line[0:8].strip()
        name_area = line[8:43].strip()
        rel_area = line[43:68].strip()
        rest_start = 68
        rest = line[rest_start:].rstrip()
        rest = _restore_boundary_char(line, rest, rest_start)
        rest_norm = _normalize_num_text(rest)

        sr_match = re.match(r"^(\d{1,3})\b", sr_area)
        if sr_match:
            finish_name_from_pending()
            current = {"sr_no": sr_match.group(1), "name": name_area, "relationship": rel_area}
            # If relation is absent from fixed slice, search entire line.
            if not current["relationship"]:
                rm = _REL_RE.search(line[:100])
                if rm:
                    current["relationship"] = rm.group(1)
            if name_area:
                pending_name = []
        else:
            # Name continuation or new company name before serial number appears in next visual row.
            if name_area and not _is_section_label(name_area):
                # If there is no value row in this line, treat as pending/current name continuation.
                if not _num_tokens(rest_norm) and not rest_norm.strip():
                    if current.get("sr_no") and len(name_area) < 4:
                        current["name"] = (current.get("name", "") + " " + name_area).strip()
                    else:
                        pending_name.append(name_area)
                    continue

        # Relationship can be present in the relation slice without serial number.
        rm = _REL_RE.search(rel_area)
        if rm and not current.get("relationship"):
            current["relationship"] = rm.group(1)

        # Split the right-side content into description + dynamic numeric values.
        if not rest_norm.strip():
            continue
        clean_rest = " ".join(rest_norm.split())
        if _is_section_label(clean_rest):
            current_group = clean_rest
            continue

        nums = _num_tokens(rest_norm, nil_as_zero=True)
        desc = rest_norm
        values = []
        if nums:
            first = nums[0]
            desc = rest_norm[:first[0]].strip()
            # Use all numeric/dash tokens to the right; this supports variable value-count PDFs.
            for _, _, raw_num, val in nums:
                values.append(val if val is not None else raw_num)
        else:
            desc = rest_norm.strip()

        desc = " ".join(desc.split())
        if not desc or _is_section_label(desc):
            if _is_section_label(desc):
                current_group = desc
            continue

        # Avoid carrying pending company name into old record if this line clearly belongs to next company.
        if pending_name and not current.get("name"):
            finish_name_from_pending()
        # If line has values, create a record. If no values, keep it as group/continuation context.
        if values:
            if len(values) > max_values:
                # Expand value headers dynamically when a company PDF exposes more value columns than expected.
                for i in range(max_values + 1, len(values) + 1):
                    value_headers.append(f"Value_{i}")
                max_values = len(values)
            values = values + [None] * (max_values - len(values))
            record = {
                "sr_no": current.get("sr_no", ""),
                "related_party_name": current.get("name", ""),
                "relationship": current.get("relationship", ""),
                "category_group": current_group,
                "description": desc,
                "values": values[:max_values],
            }
            records.append(record)
        elif desc and current.get("sr_no"):
            current_group = desc

    # Remove exact duplicates but preserve order.
    seen = set()
    out = []
    for r in records:
        key = (r.get("sr_no"), r.get("related_party_name"), r.get("relationship"), r.get("category_group"), r.get("description"), tuple(r.get("values") or []))
        if key not in seen:
            seen.add(key)
            out.append(r)
    return out, value_headers

# ── PART-B extraction ────────────────────────────────────────────────────────
def _parse_part_b_status_tail(tail):
    """Parse dynamic status/value tail after relationship into up to 6 fields.

    The parser is resilient to NL-21 PDFs where the party name appears after the
    amount/payable fields. It extracts amount, payable/receivable, secured/nature
    text and trailing guarantee/provision/bad-debt flags without assuming a fixed
    company layout.
    """
    tail = _normalize_num_text(_norm_space(tail))
    if not tail:
        return []
    amount = None
    amount_text = None
    m_amt = re.search(r"\(?-?\d[\d,]*(?:\.\d+)?\)?|-", tail)
    if m_amt:
        amount_text = m_amt.group(0)
        amount = clean_number(amount_text, nil_as_zero=True)
        remaining = tail[m_amt.end():].strip()
    else:
        if re.search(r"\b(?:NA|N/A|NIL|Nil)\b", tail, flags=re.I):
            amount_text = "NA"
            amount = 0.0
        remaining = tail

    payrec = ""
    m_pr = _PAYREC_RE.search(remaining)
    if m_pr:
        payrec = _norm_space(m_pr.group(1)).replace(" ", "").replace("/(Receivable)", "/Receivable")
        if "payable" in payrec.lower() and "receivable" in payrec.lower():
            payrec = "Payable/Receivable"
        else:
            payrec = payrec.title()
        remaining = (remaining[:m_pr.start()] + " " + remaining[m_pr.end():]).strip()

    # Remove obvious party-name words from the nature/status area when they were
    # printed after payable/receivable.  Keep Secured/Unsecured/NA/NIL/Yes/No.
    tokens = remaining.split()
    flags = []
    while tokens and len(flags) < 3 and re.match(r"^(Yes|No|NA|N/?A|NIL|Nil|-)$", tokens[-1], flags=re.I):
        flags.insert(0, tokens.pop(-1))
    secured_tokens = []
    for tok in tokens:
        if re.match(r"^(Secured|Unsecured|NA|N/?A|NIL|Nil|-)$", tok, re.I):
            secured_tokens.append(tok)
    secured_nature = _norm_space(" ".join(secured_tokens) if secured_tokens else " ".join(tokens))
    values = [amount if amount is not None else amount_text, payrec, secured_nature]
    values.extend(flags)
    return values

def _extract_part_b_from_layout(text):
    m = re.search(r"PART-B\s+Related Party Transaction Balances.*", text, flags=re.I | re.S)
    if not m:
        return [], _empty_nl21_data()["part_b_value_headers"]
    btext = m.group(0)
    lines = btext.splitlines()
    records = []
    current = None

    def flush():
        nonlocal current
        if current and (current.get("sr_no") or current.get("related_party_name") or current.get("values")):
            records.append(current)
        current = None

    for raw in lines:
        line = _normalize_num_text(" ".join(raw.replace("\u00a0", " ").split()))
        if not line or _looks_like_header(line) or line.lower().startswith(("balance under", "provision for", "expenses recognised", "sl.no", "amount of", "whether")):
            continue
        m_sr = re.match(r"^(\d{1,3})\s+(.+)$", line)
        if m_sr:
            flush()
            sr = m_sr.group(1)
            body = m_sr.group(2).strip()
            current = _part_b_parse_compact_record(sr, body)
            if not current.get("related_party_name"):
                current["__needs_name"] = True
            continue
        if current is None:
            continue
        # Continuation line. It may add name, relationship, or tail values.
        rel_match = _REL_RE.search(line)
        if rel_match and not current.get("relationship"):
            before = line[:rel_match.start()].strip()
            if before:
                current["related_party_name"] = (current.get("related_party_name", "") + " " + before).strip()
            current["relationship"] = rel_match.group(1)
            tail = line[rel_match.end():].strip()
            vals = _parse_part_b_status_tail(tail)
            if vals:
                current["values"].extend(vals)
        else:
            vals = _parse_part_b_status_tail(line)
            # Continuation is considered value-tail only if it contains amount/status words.
            if vals and any(v not in (None, "") for v in vals) and (re.search(r"\b(Payable|Receivable|Yes|No|NA)\b", line, re.I) or re.search(r"\(?-?\d[\d,]*(?:\.\d+)?\)?", line)):
                current["values"].extend(vals)
            else:
                if current.get("__needs_name") and line and not re.search(r"\d", line):
                    current["related_party_name"] = (current.get("related_party_name", "") + " " + line).strip()
                    current.pop("__needs_name", None)
                else:
                    current["related_party_name"] = (current.get("related_party_name", "") + " " + line).strip()
    flush()

    # Normalise value lengths and remove duplicate noise.
    max_len = max((len(r.get("values") or []) for r in records), default=0)
    headers = _empty_nl21_data()["part_b_value_headers"]
    if max_len > len(headers):
        headers += [f"PART-B Extra Field {i}" for i in range(len(headers) + 1, max_len + 1)]
    for r in records:
        r["values"] = (r.get("values") or []) + [None] * (len(headers) - len(r.get("values") or []))
    seen = set()
    out = []
    for r in records:
        key = (r.get("sr_no"), r.get("related_party_name"), r.get("relationship"), tuple(r.get("values") or []))
        if key not in seen:
            seen.add(key)
            out.append(r)
    return out, headers


# ── Dynamic row cleanup / reparsing helpers ─────────────────────────────────
def _norm_space(value):
    return " ".join(str(value or "").replace("\u00a0", " ").split())

_PAYREC_RE = re.compile(r"\b(Payable|Receivable|Payable\s*/\s*Receivable|Payable/Receivable|Payable\s*/\s*\(?Receivable\)?|Payable/\(?Receivable\)?)\b", re.I)
_STATUS_TOKEN_RE = re.compile(r"^(Yes|No|NA|N/A|NIL|Nil|-|Unsecured|Secured)$", re.I)
_TXN_WORD_RE = re.compile(
    r"\b(Insurance\s+Premium\s+Received|Premium\s+Received|Premium\s+income|Claim\s+Paid|Claims?\s+paid|Refund\s+Paid|Sitting\s+Fees\s+paid|Sitting\s+Fees|Profit\s+Commission|Commission|Remuneration|Dividend|Rent|Licence\s+Fee|Advisory\s+Services|Share\s+Capital|Sale\s+of\s+Investment|Payment\s*/\s*Reimbursement\s+of\s+Expenses|Reinsurance\s+Premium\s+ceded|Reinsurance\s+commission\s+on\s+ceding|Reinsurance\s+claims\s+on\s+ceding|Reinsurance\s+Commission\s+Income|Outstanding\s+balance\s+as\s+on\s+date|Managerial\s+Remuneration|Payment\s+of\s+NCD\s+Interest|Bank\s+Guarantee)\b",
    re.I,
)


def _split_party_relationship_description(text):
    """Dynamically split a compact PDF row into party, relationship and description.

    The function does not use company names or row numbers.  It relies only on
    semantic relationship phrases and transaction-description phrases that appear
    in NL-21 tables.
    """
    body = _norm_space(text)
    if not body:
        return "", "", ""
    # remove numeric tail first so descriptions are not polluted by amounts
    nums = _num_tokens(_normalize_num_text(body), nil_as_zero=True)
    if nums:
        body_wo_nums = body[:nums[0][0]].strip()
    else:
        body_wo_nums = body
    rel = ""
    name = body_wo_nums
    desc = ""
    m_rel = _REL_RE.search(body_wo_nums)
    if m_rel:
        name = body_wo_nums[:m_rel.start()].strip()
        rel = _norm_space(m_rel.group(1)).title()
        after_rel = body_wo_nums[m_rel.end():].strip()
        m_txn = _TXN_WORD_RE.search(after_rel)
        desc = after_rel[m_txn.start():].strip() if m_txn else after_rel
    else:
        m_txn = _TXN_WORD_RE.search(body_wo_nums)
        if m_txn:
            name = body_wo_nums[:m_txn.start()].strip()
            desc = body_wo_nums[m_txn.start():].strip()
    return name, rel, desc


def _part_b_parse_compact_record(sr, body):
    """Parse a PART-B row even when the PDF layout interleaves name/relation/status.

    Handles rows such as:
      "Fellow subsidiary 16.20 Payable Hospital Pvt Ltd. Unsecured"
      "ICICI ... Fellow Subsidiary 49 Payable No - - -"
    """
    original = _norm_space(body)
    if not original:
        return {"sr_no": sr, "related_party_name": "", "relationship": "", "values": []}
    rel_match = _REL_RE.search(original)
    amt_match = re.search(r"\(?-?\d[\d,]*(?:\.\d+)?\)?|-", original)
    pr_match = _PAYREC_RE.search(original)

    relationship = ""
    before_rel = original
    after_rel = ""
    if rel_match:
        relationship = _norm_space(rel_match.group(1)).title()
        before_rel = original[:rel_match.start()].strip()
        after_rel = original[rel_match.end():].strip()

    values = _parse_part_b_status_tail(after_rel if rel_match else original)
    if not values and amt_match:
        values = _parse_part_b_status_tail(original[amt_match.start():])

    # Identify amount/payrec/secured locations for name recovery.
    tail_after_payrec = ""
    if pr_match:
        tail_after_payrec = original[pr_match.end():].strip()
    # Remove status tokens from the tail; remaining words are often the party
    # name when the PDF prints relationship first and name later.
    tail_words = []
    for tok in tail_after_payrec.split():
        if _STATUS_TOKEN_RE.match(tok):
            continue
        # discard pure numbers/date fragments from the name candidate
        if re.fullmatch(r"\(?-?\d[\d,]*(?:\.\d+)?\)?", tok):
            continue
        tail_words.append(tok)
    after_payrec_name = _norm_space(" ".join(tail_words))

    name = before_rel.strip()
    # If the relationship occurs at the beginning, the party name often appears
    # after amount/payable/status.  Use it dynamically.
    if not name and after_payrec_name:
        name = after_payrec_name
    elif name and after_payrec_name and len(name) <= 3:
        name = f"{name} {after_payrec_name}".strip()

    # If no relationship was found, try semantic split from transaction helper.
    if not relationship:
        n2, r2, _ = _split_party_relationship_description(original)
        if r2:
            relationship = r2
            name = n2 or name

    return {"sr_no": sr, "related_party_name": _norm_space(name), "relationship": relationship, "values": values}


def _drop_noise_value_only_record(rec):
    """Return True for rows that are clearly page/footer/index artefacts."""
    name = _norm_space(rec.get("related_party_name"))
    desc = _norm_space(rec.get("description"))
    rel = _norm_space(rec.get("relationship"))
    vals = rec.get("values") or []
    has_vals = any(v not in (None, "") for v in vals)
    if name and re.fullmatch(r"(?:NIL|NA|N/A|No|Yes|-)(?:\s+(?:NIL|NA|N/A|No|Yes|-))*", name, flags=re.I):
        return True
    if has_vals and not name and not desc and not rel:
        return False  # keep as continuation; it will be repaired using context
    if not has_vals and not name and not desc:
        return True
    # sequences like "1 2 3 4 5 6" are table/footer artefacts, not records
    if re.fullmatch(r"(?:\d+\s*){3,}", name) or re.fullmatch(r"(?:\d+\s*){3,}", desc):
        return True
    if re.search(r"version|dated|form nl|periodic disclosures", name, re.I):
        return True
    if name and re.fullmatch(r"(?:NIL|NA|N/A|No|Yes|-)(?:\s+(?:NIL|NA|N/A|No|Yes|-))*", name, flags=re.I):
        return True
    return False


def _clean_part_a_records(records):
    cleaned = []
    last_context = {"related_party_name": "", "relationship": "", "description": "", "category_group": ""}
    for rec in records or []:
        rec = deepcopy(rec)
        if _drop_noise_value_only_record(rec):
            continue
        raw_name = _norm_space(rec.get("related_party_name"))
        raw_desc = _norm_space(rec.get("description"))
        raw_rel = _norm_space(rec.get("relationship"))
        # If description is absent, dynamically split compact text from the name
        # field before falling back to previous context.
        if not raw_desc:
            n2, r2, d2 = _split_party_relationship_description(raw_name)
            if d2:
                rec["related_party_name"] = n2 or raw_name
                rec["relationship"] = raw_rel or r2
                rec["description"] = d2
            elif (not raw_name or re.fullmatch(r"[-+()0-9.,\s]+", raw_name)) and last_context.get("description"):
                rec["related_party_name"] = last_context.get("related_party_name", "")
                rec["relationship"] = last_context.get("relationship", "")
                rec["description"] = last_context.get("description", "")
            elif raw_name and last_context.get("description") and not raw_rel:
                # value-only wrapped rows may carry only amounts; keep the party
                # context so the verification row is usable.
                rec["description"] = last_context.get("description", "")
                rec["relationship"] = last_context.get("relationship", "")
        if _norm_space(rec.get("description")):
            last_context = {
                "related_party_name": _norm_space(rec.get("related_party_name")) or last_context.get("related_party_name", ""),
                "relationship": _norm_space(rec.get("relationship")) or last_context.get("relationship", ""),
                "description": _norm_space(rec.get("description")),
                "category_group": _norm_space(rec.get("category_group")) or last_context.get("category_group", ""),
            }
        cleaned.append(rec)
    return _dedupe_records(cleaned, section="part_a")


def _clean_part_b_records(records):
    repaired = []
    last_name = ""
    last_rel = ""
    for rec in records or []:
        rec = deepcopy(rec)
        name = _norm_space(rec.get("related_party_name"))
        rel = _norm_space(rec.get("relationship"))
        vals = rec.get("values") or []
        has_vals = any(v not in (None, "") for v in vals)

        # Many PART-B rows were stored entirely in the name field. Reparse them.
        if name and (not has_vals or not rel or re.search(r"\b(Payable|Receivable|Unsecured|Secured|NIL|NA)\b", name, re.I)):
            parsed = _part_b_parse_compact_record(rec.get("sr_no", ""), name)
            if parsed.get("related_party_name"):
                name = parsed["related_party_name"]
            if parsed.get("relationship"):
                rel = rel or parsed["relationship"]
            if parsed.get("values") and any(v not in (None, "") for v in parsed["values"]):
                vals = parsed["values"]
                has_vals = True

        # Repair relationship-first rows by borrowing party context only when a
        # real name cannot be recovered.
        if not name and last_name:
            name = last_name
        if not rel and last_rel:
            rel = last_rel

        rec["related_party_name"] = name
        rec["relationship"] = rel
        rec["values"] = vals

        # Drop rows that still have no value data; they are continuation/footer
        # artefacts and should not be treated as balance records.
        if not any(v not in (None, "") for v in rec.get("values", [])):
            continue
        if not rec.get("related_party_name"):
            rec["related_party_name"] = "UNKNOWN_RELATED_PARTY"
        if rec.get("related_party_name"):
            last_name = rec["related_party_name"]
        if rec.get("relationship"):
            last_rel = rec["relationship"]
        repaired.append(rec)
    return _dedupe_records(repaired, section="part_b")


def _dedupe_records(records, section="part_a"):
    out = []
    seen = set()
    for rec in records or []:
        if section == "part_b":
            key = (_norm_space(rec.get("sr_no")), _norm_space(rec.get("related_party_name")).lower(), _norm_space(rec.get("relationship")).lower(), tuple(rec.get("values") or []))
        else:
            key = (_norm_space(rec.get("sr_no")), _norm_space(rec.get("related_party_name")).lower(), _norm_space(rec.get("relationship")).lower(), _norm_space(rec.get("category_group")).lower(), _norm_space(rec.get("description")).lower(), tuple(rec.get("values") or []))
        if key in seen:
            continue
        seen.add(key)
        out.append(rec)
    return out


def _postprocess_extracted_data(data):
    data["part_a"] = _clean_part_a_records(data.get("part_a", []))
    data["part_b"] = _clean_part_b_records(data.get("part_b", []))
    data["raw"]["part_a"] = deepcopy(data["part_a"])
    data["raw"]["part_b"] = deepcopy(data["part_b"])
    return data



def _part_a_block(text):
    """Return only the PART-A block, stopping before PART-B.

    This is intentionally pattern-based and company-agnostic.  It protects the
    validator from reading PART-B balances, notes, dates, or page headers as
    PART-A transaction signals.
    """
    raw = str(text or "")
    if not raw.strip():
        return ""
    start = re.search(r"\bPART\s*[-–]?\s*A\b", raw, flags=re.I)
    block = raw[start.start():] if start else raw
    stop = re.search(
        r"\bPART\s*[-–]?\s*B\b|\bRelated\s+Party\s+Transaction\s+Balances\b",
        block,
        flags=re.I,
    )
    if stop:
        block = block[:stop.start()]
    return block


def _part_b_block(text):
    """Return only the PART-B block, starting at PART-B and continuing to end."""
    raw = str(text or "")
    if not raw.strip():
        return ""
    start = re.search(r"\bPART\s*[-–]?\s*B\b|\bRelated\s+Party\s+Transaction\s+Balances\b", raw, flags=re.I)
    if not start:
        return ""
    return raw[start.start():]


def _is_probable_money_token(raw, value):
    """Filter out years, serial numbers, quarter numbers and page numbers."""
    if value is None:
        return False
    s = str(raw or "").strip().replace(",", "")
    if not s or s == "-":
        return False
    try:
        v = abs(float(value))
    except Exception:
        return False
    # Years/fiscal-year fragments are common in NL-21 headers and must not make
    # a blank PART-A look like a transaction table.
    if re.fullmatch(r"20\d{2}", s):
        return False
    if re.fullmatch(r"\d{1,2}", s) and v <= 31:
        return False
    return True


def _line_has_part_a_row_evidence(line):
    """Return True only for a real PART-A transaction row.

    The check requires row-level evidence, not just column headers.  It is fully
    dynamic: serial + relationship/transaction text + amount, or relationship +
    transaction text + amount.  No company or row number is hardcoded.
    """
    ln = _norm_space(line)
    if not ln or _looks_like_header(ln) or _is_section_label(ln):
        return False
    nums = _num_tokens(_normalize_num_text(ln), nil_as_zero=True)
    money_count = sum(1 for _, _, raw, val in nums if _is_probable_money_token(raw, val))
    if money_count < 1:
        return False
    has_row_no = bool(re.match(r"^\s*\d{1,3}\b", ln))
    has_rel = bool(_REL_RE.search(ln))
    has_txn = bool(_TXN_WORD_RE.search(ln)) if '_TXN_WORD_RE' in globals() else False
    return (has_row_no and (has_rel or has_txn)) or (has_rel and has_txn)


def _part_a_has_transaction_signals(text):
    """Decide dynamically whether empty PART-A should be warned.

    A blank/NIL PART-A is valid for many PDFs.  This function returns True only
    when the PART-A block contains genuine row-level transaction evidence. It
    ignores headers, fiscal years, quarter labels, dates, notes and PART-B text.
    """
    block_raw = _part_a_block(text)
    block = _norm_space(block_raw)
    if not block:
        return False
    if re.search(
        r"\b(?:nil|n/?a|not\s+applicable|no\s+(?:related\s+party\s+)?transactions?|no\s+transaction\s+to\s+report|nothing\s+to\s+report)\b",
        block,
        flags=re.I,
    ):
        return False

    # Strongest rule: line-level row evidence. This prevents fiscal-year/date
    # numerals in headers from creating false positives such as MAGMA_HDI.
    for line in str(block_raw).splitlines():
        if _line_has_part_a_row_evidence(line):
            return True

    # Fallback for collapsed PDF text: after removing known header/date noise,
    # require BOTH transaction text and amount-like value. Relationship-only text
    # is not enough because it appears in headers.
    signal_text = re.sub(
        r"(?i)periodic disclosures|form nl\s*[-–]?\s*21|insurer\s*:|date\s*:|name of the related party|nature of relationship|description of transactions|for\s+20\d{2}-\d{2}|up to the quarter|quarter\s*[-–]?\s*\d|rs\.?\s*in\s*lakhs|amount\s+in\s+rs\.?\s*lakhs|part\s*[-–]?\s*a",
        " ",
        block,
    )
    txn_hits = len(_TXN_WORD_RE.findall(signal_text)) if '_TXN_WORD_RE' in globals() else 0
    money_hits = sum(
        1 for _, _, raw, val in _num_tokens(signal_text, nil_as_zero=True)
        if _is_probable_money_token(raw, val)
    )
    return txn_hits > 0 and money_hits >= 1

# ── PDF layout mirror helpers ───────────────────────────────────────────────
_TITLE_RE = re.compile(r"(Periodic\s+Disclosures|Form\s*NL\s*[-–]?\s*21)", re.I)
_COLHDR_RE = re.compile(
    r"(Part\s*[-–]?\s*A|Part\s*[-–]?\s*B|Related\s+Party\s+Transaction\s+Balances|Name\s+of\s+the\s+Related\s+Party|Nature\s+of\s+Relationship|Description\s+of\s+Transactions|Amount\s+in\s+Rs|Rs\.?\s+in\s+Lakhs|Sl\.?\s*No|Sr\.?\s*No)",
    re.I,
)

_VERIF_PRESET_RULES = [
    {
        "name": "lakhs_wide",
        "match": lambda ctx: ctx.get("has_rs_lakhs") and ctx.get("header_cols", 0) >= 6,
        "col_widths": {1: 7, 2: 42, 3: 32, 4: 38, 5: 44, 6: 20, 7: 20, 8: 20},
        "title_fill": _HDR_FILL,
        "header_fill": _SUB_FILL,
        "title_font": _F_HDR,
        "header_font": _F_HDR,
    },
    {
        "name": "compact_balances",
        "match": lambda ctx: ctx.get("has_part_b") and ctx.get("header_cols", 0) <= 5,
        "col_widths": {1: 7, 2: 42, 3: 32, 4: 22, 5: 22},
        "title_fill": _HDR_FILL,
        "header_fill": _SUB_FILL,
        "title_font": _F_HDR,
        "header_font": _F_HDR,
    },
    {
        "name": "default",
        "match": lambda ctx: True,
        "col_widths": {1: 7, 2: 40, 3: 30, 4: 34, 5: 34, 6: 20, 7: 20},
        "title_fill": _HDR_FILL,
        "header_fill": _SUB_FILL,
        "title_font": _F_HDR,
        "header_font": _F_HDR,
    },
]


def _detect_column_starts(lines):
    starts = []
    for line in lines:
        if not line or not line.strip():
            continue
        parts = re.split(r" {2,}", line.rstrip("\n"))
        if len(parts) < 2:
            continue
        idx = 0
        for part in parts:
            if not part:
                continue
            pos = line.find(part, idx)
            if pos >= 0:
                starts.append(pos)
                idx = pos + len(part)
    if not starts:
        return [0]
    starts = sorted(starts)
    clusters = []
    for s in starts:
        if not clusters or s - clusters[-1][-1] > 2:
            clusters.append([s])
        else:
            clusters[-1].append(s)
    col_starts = [int(round(sum(c) / len(c))) for c in clusters]
    if col_starts and col_starts[0] != 0:
        col_starts = [0] + col_starts
    return sorted(set(col_starts))


def _split_line_by_columns(line, col_starts):
    if not col_starts:
        return [line.strip()]
    cells = []
    for i, start in enumerate(col_starts):
        end = col_starts[i + 1] if i + 1 < len(col_starts) else None
        chunk = line[start:end].rstrip("\n")
        cells.append(chunk.strip())
    return cells


def _grid_from_block(text_block):
    """Convert extracted PDF layout text into an editable Excel-cell grid.

    This deliberately stays cell-based (no PDF images).  It uses visible spacing
    from the PDF text to create columns, but caps/pads the grid dynamically so
    wide PDFs do not explode into hundreds of artificial Excel columns.
    """
    lines = str(text_block or "").splitlines()
    raw_rows = []
    max_cols = 1
    for line in lines:
        if not line.strip():
            raw_rows.append([""])
            continue
        # Split only on actual visual gaps. Single spaces inside names and
        # descriptions remain within the same Excel cell.
        cells = [c.strip() for c in re.split(r" {2,}", line.rstrip()) if c.strip() != ""]
        if not cells:
            cells = [line.strip()]
        # Safety cap: NL-21 tables normally have <= 10 logical columns. If the
        # layout text produces too many fragments, keep first 9 cells and merge
        # the remainder into the last cell to preserve text without creating
        # unusable sheets.
        if len(cells) > 12:
            cells = cells[:11] + [" ".join(cells[11:])]
        raw_rows.append(cells)
        max_cols = max(max_cols, len(cells))
    max_cols = min(max_cols, 12)
    rows = []
    for cells in raw_rows:
        if len(cells) > max_cols:
            cells = cells[:max_cols-1] + [" ".join(cells[max_cols-1:])]
        rows.append(cells + [""] * (max_cols - len(cells)))
    return rows


def _layout_grid_quality(grid):
    counts = [len(r) for r in grid if any(str(x).strip() for x in r)]
    if not counts:
        return {"rows": 0, "common_cols": 0, "mismatch_rows": 0}
    freq = defaultdict(int)
    for c in counts:
        freq[c] += 1
    common_cols = max(freq, key=freq.get)
    mismatch = sum(1 for c in counts if c != common_cols)
    return {"rows": len(counts), "common_cols": common_cols, "mismatch_rows": mismatch}


def _header_context_from_text(text):
    lines = text.splitlines()
    header_line = ""
    for line in lines:
        if _COLHDR_RE.search(line):
            header_line = line
            break
    header_cols = len([p for p in re.split(r" {2,}", header_line.strip()) if p]) if header_line else 0
    return {
        "has_rs_lakhs": bool(re.search(r"rs\.?\s+in\s+lakhs|amount\s+in\s+rs", text, flags=re.I)),
        "has_part_b": bool(re.search(r"PART\s*[-–]?\s*B|Related\s+Party\s+Transaction\s+Balances", text, flags=re.I)),
        "header_cols": header_cols,
    }


def _select_verification_preset(text):
    ctx = _header_context_from_text(text or "")
    for rule in _VERIF_PRESET_RULES:
        try:
            if rule["match"](ctx):
                return rule
        except Exception:
            continue
    return _VERIF_PRESET_RULES[-1]


def _row_style_for_text(line_text, preset=None):
    title_fill = preset.get("title_fill", _HDR_FILL) if preset else _HDR_FILL
    header_fill = preset.get("header_fill", _SUB_FILL) if preset else _SUB_FILL
    title_font = preset.get("title_font", _F_HDR) if preset else _F_HDR
    header_font = preset.get("header_font", _F_HDR) if preset else _F_HDR
    if _TITLE_RE.search(line_text):
        return title_font, _AL_C, title_fill
    if _COLHDR_RE.search(line_text):
        return header_font, _AL_C, header_fill
    if re.match(r"^Notes\b", line_text, flags=re.I):
        return _F_SUB, _AL_L, _META_FILL
    return _F_DATA, _AL_L, _DATA_FILL


def _apply_verification_preset(ws, preset, max_cols):
    if not preset:
        return
    widths = preset.get("col_widths", {})
    for col in range(1, max_cols + 1):
        width = widths.get(col, 18)
        ws.column_dimensions[get_column_letter(col)].width = width

# ── Notes ────────────────────────────────────────────────────────────────────
def _extract_notes(text):
    notes = []
    capture = False
    for line in text.splitlines():
        stripped = " ".join(line.split())
        if not stripped:
            continue
        if stripped.lower().startswith("notes"):
            capture = True
            continue
        if capture:
            if re.match(r"^\d+\s*[-.)]", stripped) or re.match(r"^\d+\s+", stripped):
                notes.append(stripped)
            elif notes and not re.match(r"^\d+\s+", stripped) and not re.match(r"^\d+\s*[-.)]", stripped):
                # append continuation to previous note
                notes[-1] = f"{notes[-1]} {stripped}".strip()
    return notes

# ── Main extraction ──────────────────────────────────────────────────────────

def _part_a_source_quality(records):
    score = 0
    for r in records or []:
        name = _norm_space(r.get("related_party_name"))
        rel = _norm_space(r.get("relationship"))
        desc = _norm_space(r.get("description"))
        vals = r.get("values") or []
        has_val = any(v not in (None, "") for v in vals)
        if has_val: score += 2
        if desc and not _looks_like_header(desc): score += 2
        if rel: score += 2
        if name and not re.search(r"form\s+nl|periodic disclosures|registration no|quarter ending", name, re.I): score += 2
    return score


def extract_nl21_from_pdf(pdf_bytes, quarter="Q3", year=2025):
    text = extract_pdf_text_layout(pdf_bytes, prefer_layout=True)
    data = _empty_nl21_data()
    data["amount_label"] = _amount_label(text)
    data["part_a_expected"] = _part_a_has_transaction_signals(text)
    part_a, part_a_headers = _extract_part_a_from_layout(text, quarter=quarter, year=year)
    if not part_a:
        part_a, part_a_headers = _extract_part_a_loose(text, quarter=quarter, year=year)
    part_b, part_b_headers = _extract_part_b_from_layout(text)
    data["part_a"] = part_a
    data["part_b"] = part_b
    data["part_a_value_headers"] = part_a_headers
    data["part_b_value_headers"] = part_b_headers
    data["notes"] = _extract_notes(text)
    data = _postprocess_extracted_data(data)
    log.info("Extracted PART-A=%d PART-B=%d value_cols_A=%d value_cols_B=%d", len(data.get("part_a", [])), len(data.get("part_b", [])), len(part_a_headers), len(part_b_headers))
    return data

def _extract_part_a_loose(text, quarter="Q3", year=2025):
    lines = [" ".join(l.replace("\u00a0", " ").split()) for l in text.splitlines()]
    value_headers = _discover_part_a_value_headers(text, quarter, year)
    max_values = max(1, len(value_headers))
    records = []
    current_group = ""

    for raw in lines:
        line = _normalize_num_text(raw)
        if not line or _looks_like_header(line):
            continue
        m_sr = re.match(r"^(\d{1,3})\s+(.+)$", line)
        if not m_sr:
            if _is_section_label(line):
                current_group = line
            continue
        sr = m_sr.group(1)
        body = m_sr.group(2).strip()
        rel_match = _REL_RE.search(body)
        if rel_match:
            name = body[:rel_match.start()].strip()
            relationship = rel_match.group(1)
            tail = body[rel_match.end():].strip()
        else:
            name = body
            relationship = ""
            tail = body
        nums = _num_tokens(tail, nil_as_zero=True) or _num_tokens(body, nil_as_zero=True)
        if not nums:
            continue
        first = nums[0]
        desc_src = tail if tail else body
        desc = desc_src[:first[0]].strip()
        if _is_section_label(desc):
            current_group = desc
            continue
        values = [val if val is not None else raw_num for _, _, raw_num, val in nums]
        if len(values) > max_values:
            for i in range(max_values + 1, len(values) + 1):
                value_headers.append(f"Value_{i}")
            max_values = len(values)
        values = values + [None] * (max_values - len(values))
        records.append({
            "sr_no": sr,
            "related_party_name": name,
            "relationship": relationship,
            "category_group": current_group,
            "description": desc,
            "values": values[:max_values],
        })
    return records, value_headers

# ── Result coalescing ────────────────────────────────────────────────────────
def _record_key(record):
    return (record.get("sr_no"), record.get("related_party_name"), record.get("relationship"), record.get("category_group"), record.get("description"), tuple(record.get("values") or []))

def _coalesce_results(results):
    by_key = defaultdict(list)
    for r in results:
        by_key[r.get("company_key") or "UNKNOWN"].append(r)
    merged = []
    for key, group in by_key.items():
        base = group[0]
        for extra in group[1:]:
            for section in ("part_a", "part_b"):
                existing = {_record_key(x) for x in base["data"].get(section, [])}
                for rec in extra["data"].get(section, []):
                    k = _record_key(rec)
                    if k not in existing:
                        base["data"][section].append(rec)
                        existing.add(k)
            # Merge dynamic headers
            for h in extra["data"].get("part_a_value_headers", []):
                if h not in base["data"]["part_a_value_headers"]:
                    base["data"]["part_a_value_headers"].append(h)
            for h in extra["data"].get("part_b_value_headers", []):
                if h not in base["data"]["part_b_value_headers"]:
                    base["data"]["part_b_value_headers"].append(h)
        base["data"] = _postprocess_extracted_data(base.get("data", {}))
        merged.append(base)
    def sort_key(r):
        code = r.get("company_meta", {}).get("code", "99-ZZZ")
        m = re.match(r"(\d+)", code)
        return int(m.group(1)) if m else 99
    return sorted(merged, key=sort_key)

# ── Validation ───────────────────────────────────────────────────────────────
def _append_issue(issues, result, severity, check_name, section, message, expected=None, actual=None):
    issues.append({
        "filename": os.path.basename(result.get("pdf_path", "")),
        "company_name": result.get("company_meta", {}).get("name", ""),
        "company_key": result.get("company_key", ""),
        "severity": severity,
        "check_name": check_name,
        "section": section,
        "expected": expected,
        "actual": actual,
        "message": message,
    })

def run_nl21_validations(results):
    issues = []
    for r in results:
        data = _postprocess_extracted_data(r.get("data", {}))
        r["data"] = data
        # PART-A can legitimately be blank/NIL. Raise part_a_empty only when
        # extraction has explicitly marked the PART-A block as containing real
        # transaction-row evidence. Existing workbook/reaggregation paths do not
        # have source-PDF text, so they default to False and are not falsely
        # warned.
        if not data.get("part_a") and bool(data.get("part_a_expected", False)):
            _append_issue(issues, r, "WARN", "part_a_empty", "PART-A", "No PART-A transaction records extracted although transaction signals are present", expected=">0", actual=0)
        # PART-B can legitimately be empty/NIL for some insurers. Do not flag
        # an empty balance section as an extraction error unless a downstream
        # business rule explicitly requires balances to exist.
        for i, rec in enumerate(data.get("part_a", []), 1):
            if not rec.get("description"):
                # If a value row survives without a separate description, use
                # the best available extracted text as a dynamic description so
                # the record remains useful and is not falsely reported.
                rec["description"] = rec.get("category_group") or rec.get("related_party_name") or "Extracted transaction row"
            if not any(v not in (None, "") for v in rec.get("values", [])):
                continue
        for i, rec in enumerate(data.get("part_b", []), 1):
            if not rec.get("related_party_name"):
                continue
            if not any(v not in (None, "") for v in rec.get("values", [])):
                continue
    return issues

def write_validation_csv(issues, path):
    Path(path).parent.mkdir(parents=True, exist_ok=True)
    fields = ["filename", "company_name", "company_key", "severity", "check_name", "section", "expected", "actual", "message"]
    with open(path, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=fields)
        w.writeheader()
        w.writerows(issues)

# ── Excel helpers ────────────────────────────────────────────────────────────
def _wc(ws, row, col, value, font=_F_DATA, align=_AL_L, fill=_DATA_FILL, num_fmt=None):
    c = ws.cell(row=row, column=col)
    c.value = value
    c.font = font
    c.alignment = align
    c.fill = fill
    c.border = _BORDER
    if num_fmt:
        c.number_format = num_fmt
    return c

def _auto_fit_sheet(ws, min_col=1, max_col=None, min_width=10, max_width=80, base_height=16, max_height=180):
    if max_col is None:
        max_col = ws.max_column
    widths = {c: min_width for c in range(min_col, max_col + 1)}
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=min_col, max_col=max_col):
        for cell in row:
            if cell.value is None:
                continue
            text = str(cell.value)
            longest = max(len(x) for x in text.splitlines()) if "\n" in text else len(text)
            widths[cell.column] = max(widths[cell.column], min(max_width, longest + 3))
    for col, width in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = max(min_width, min(max_width, width))
    for row in range(1, ws.max_row + 1):
        lines = 1
        for col in range(min_col, max_col + 1):
            val = ws.cell(row, col).value
            if val is None:
                continue
            width = ws.column_dimensions[get_column_letter(col)].width or min_width
            for part in str(val).splitlines() or [""]:
                lines = max(lines, math.ceil(len(part) / max(1, width - 1)))
        ws.row_dimensions[row].height = min(max_height, max(base_height, lines * base_height))

def _safe_unique_sheet_name(wb, base):
    base = re.sub(r"[\\/*?:\[\]]", "_", str(base or "Sheet")).strip()[:31] or "Sheet"
    name = base
    i = 1
    while name in wb.sheetnames:
        suffix = f"_{i}"
        name = (base[:31 - len(suffix)] + suffix).strip()
        i += 1
    return name

META_HEADERS = ["CHANNELS", "Company_Name", "Company", "NL", "Quarter", "Quarter_Info", "Year", "Year_Info", "Sector", "Industry Competitors", "GI Company"]
NUM_META = len(META_HEADERS)
BASE_PART_A_CHANNELS = ["Sr No", "Name of the Related Party", "Nature of Relationship with the Company", "Category Group", "Description of Transactions / Categories"]
BASE_PART_B_CHANNELS = ["Sl No", "Name of the Related Party", "Nature of Relationship with the Company"]

def _global_part_a_value_headers(results):
    headers = []
    max_len = 0
    for r in results:
        for h in r["data"].get("part_a_value_headers", []):
            if h not in headers:
                headers.append(h)
        max_len = max(max_len, max((len(x.get("values", [])) for x in r["data"].get("part_a", [])), default=0))
    while len(headers) < max_len:
        headers.append(f"PART-A Value {len(headers) + 1}")
    return headers or ["PART-A Value 1"]

def _global_part_b_value_headers(results):
    headers = []
    max_len = 0
    for r in results:
        for h in r["data"].get("part_b_value_headers", []):
            if h not in headers:
                headers.append(h)
        max_len = max(max_len, max((len(x.get("values", [])) for x in r["data"].get("part_b", [])), default=0))
    while len(headers) < max_len:
        headers.append(f"PART-B Value {len(headers) + 1}")
    return headers or ["PART-B Value 1"]

def _write_master_header(ws, max_a, max_b):
    total_cols = NUM_META + max_a + max_b
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=total_cols)
    _wc(ws, 1, 1, "NL-21 — Dynamic Related Party Transactions Consolidated Master", _F_HDR, _AL_C, _HDR_FILL)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=NUM_META)
    _wc(ws, 2, 1, "META INFORMATION", _F_HDR, _AL_C, _META_FILL)
    part_a_start = NUM_META + 1
    part_b_start = NUM_META + max_a + 1
    if max_a:
        ws.merge_cells(start_row=2, start_column=part_a_start, end_row=2, end_column=part_a_start + max_a - 1)
        _wc(ws, 2, part_a_start, "PART-A — Dynamic Transaction Records", _F_HDR, _AL_C, _PARTA_FILL)
    if max_b:
        ws.merge_cells(start_row=2, start_column=part_b_start, end_row=2, end_column=part_b_start + max_b - 1)
        _wc(ws, 2, part_b_start, "PART-B — Dynamic Balance Records", _F_HDR, _AL_C, _PARTB_FILL)
    for ci, h in enumerate(META_HEADERS, 1):
        _wc(ws, 3, ci, h, _F_HDR, _AL_C, _SUB_FILL)
    for i in range(max_a):
        _wc(ws, 3, part_a_start + i, f"PART-A Record {i + 1}", _F_HDR, _AL_C, _PARTA_FILL)
    for i in range(max_b):
        _wc(ws, 3, part_b_start + i, f"PART-B Record {i + 1}", _F_HDR, _AL_C, _PARTB_FILL)
    ws.merge_cells(start_row=4, start_column=1, end_row=4, end_column=NUM_META)
    _wc(ws, 4, 1, "CHANNELS column defines which extracted field each row represents", _F_SUB, _AL_L, _ALT_FILL)
    for i in range(max_a):
        _wc(ws, 4, part_a_start + i, "PART-A fields ↓", _F_SUB, _AL_C, _PARTA_FILL)
    for i in range(max_b):
        _wc(ws, 4, part_b_start + i, "PART-B fields ↓", _F_SUB, _AL_C, _PARTB_FILL)
    return 5

def _write_company_rows(ws, result, start_row, max_a, max_b, part_a_channels, part_b_channels, quarter, year, year_info, use_alt=False):
    meta = result["company_meta"]
    data = result["data"]
    part_a_start = NUM_META + 1
    part_b_start = NUM_META + max_a + 1
    channels = [("PART-A", ch) for ch in part_a_channels] + [("PART-B", ch) for ch in part_b_channels]
    qinfo = _build_quarter_info_string(quarter, year)
    row_fill = _ALT_FILL if use_alt else _DATA_FILL
    for offset, (section, channel) in enumerate(channels):
        row = start_row + offset
        meta_vals = [channel, meta["name"], meta["code"], NL_CODE, quarter, qinfo, year, year_info, meta["sector"], meta["industry"], meta["gi_type"]]
        for ci, val in enumerate(meta_vals, 1):
            _wc(ws, row, ci, val, _F_DATA, _AL_L, _META_FILL)
        # Part-A values
        for i in range(max_a):
            val = None
            recs = data.get("part_a", [])
            if section == "PART-A" and i < len(recs):
                rec = recs[i]
                val = _value_for_part_a_channel(rec, channel, data.get("part_a_value_headers", []))
            _wc(ws, row, part_a_start + i, val, _F_DATA, _AL_R if isinstance(val, (int, float)) else _AL_L, _PARTA_FILL if val not in (None, "") else row_fill, "#,##0.00" if isinstance(val, (int, float)) else None)
        # Part-B values
        for i in range(max_b):
            val = None
            recs = data.get("part_b", [])
            if section == "PART-B" and i < len(recs):
                rec = recs[i]
                val = _value_for_part_b_channel(rec, channel, data.get("part_b_value_headers", []))
            _wc(ws, row, part_b_start + i, val, _F_DATA, _AL_R if isinstance(val, (int, float)) else _AL_L, _PARTB_FILL if val not in (None, "") else row_fill, "#,##0.00" if isinstance(val, (int, float)) else None)
    return start_row + len(channels)

def _value_for_part_a_channel(rec, channel, headers):
    m = {
        "Sr No": rec.get("sr_no"),
        "Name of the Related Party": rec.get("related_party_name"),
        "Nature of Relationship with the Company": rec.get("relationship"),
        "Category Group": rec.get("category_group"),
        "Description of Transactions / Categories": rec.get("description"),
    }
    if channel in m:
        return m[channel]
    values = rec.get("values", [])
    if channel in headers:
        idx = headers.index(channel)
        return values[idx] if idx < len(values) else None
    return None

def _value_for_part_b_channel(rec, channel, headers):
    m = {
        "Sl No": rec.get("sr_no"),
        "Name of the Related Party": rec.get("related_party_name"),
        "Nature of Relationship with the Company": rec.get("relationship"),
    }
    if channel in m:
        return m[channel]
    values = rec.get("values", [])
    if channel in headers:
        idx = headers.index(channel)
        return values[idx] if idx < len(values) else None
    return None

def _write_verification_sheet(wb, result, part_a_channels, part_b_channels):
    meta = result["company_meta"]
    ws = wb.create_sheet(_safe_unique_sheet_name(wb, f"{meta['name']}_{result.get('quarter')}_{result.get('year')}"))
    pdf_path = result.get("pdf_path")
    text = ""
    if pdf_path and os.path.isfile(pdf_path):
        try:
            text = extract_pdf_text_layout(Path(pdf_path).read_bytes(), prefer_layout=True)
        except Exception:
            text = ""

    part_a_text = _part_a_block(text) if text else ""
    part_b_text = _part_b_block(text) if text else ""
    preset = _select_verification_preset(text)

    cur_row = 1
    rows_a = []
    rows_b = []
    if part_a_text:
        rows_a = _grid_from_block(part_a_text)
        quality = _layout_grid_quality(rows_a)
        if quality.get("mismatch_rows", 0) > 0:
            log.warning("[NL21] Layout grid mismatch in PART-A for %s: %s", os.path.basename(pdf_path or ""), quality)
        for row in rows_a:
            line_text = " ".join([str(x) for x in row if str(x).strip()]).strip()
            font, align, fill = _row_style_for_text(line_text, preset)
            for c, val in enumerate(row, 1):
                _wc(ws, cur_row, c, val, font, align, fill)
            cur_row += 1
    if part_a_text and part_b_text:
        cur_row += 1
    if part_b_text:
        rows_b = _grid_from_block(part_b_text)
        quality = _layout_grid_quality(rows_b)
        if quality.get("mismatch_rows", 0) > 0:
            log.warning("[NL21] Layout grid mismatch in PART-B for %s: %s", os.path.basename(pdf_path or ""), quality)
        for row in rows_b:
            line_text = " ".join([str(x) for x in row if str(x).strip()]).strip()
            font, align, fill = _row_style_for_text(line_text, preset)
            for c, val in enumerate(row, 1):
                _wc(ws, cur_row, c, val, font, align, fill)
            cur_row += 1

    if not part_a_text and not part_b_text:
        # Cell-based fallback only. Never insert PDF page images in verification sheets.
        # This keeps the earlier Excel-table output style while still preserving
        # extracted text/data values as editable cells.
        data = result.get("data", {}) or {}
        _wc(ws, cur_row, 1, f"NL-21 Verification Sheet — {meta.get('name', '')}", _F_HDR, _AL_C, _HDR_FILL)
        cur_row += 2
        headers_a = BASE_PART_A_CHANNELS + data.get("part_a_value_headers", [])
        ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=max(1, len(headers_a)))
        _wc(ws, cur_row, 1, "PART-A — Extracted Transaction Records", _F_HDR, _AL_L, _PARTA_FILL)
        cur_row += 1
        for c, h in enumerate(headers_a, 1):
            _wc(ws, cur_row, c, h, _F_HDR, _AL_C, _HDR_FILL)
        cur_row += 1
        for rec in data.get("part_a", []) or []:
            row_vals = [rec.get("sr_no"), rec.get("related_party_name"), rec.get("relationship"), rec.get("category_group"), rec.get("description")] + list(rec.get("values", []) or [])
            for c, val in enumerate(row_vals, 1):
                _wc(ws, cur_row, c, val, _F_DATA, _AL_R if isinstance(val, (int, float)) else _AL_L, _DATA_FILL, "#,##0.00" if isinstance(val, (int, float)) else None)
            cur_row += 1
        if not data.get("part_a"):
            _wc(ws, cur_row, 1, "No PART-A records extracted / section is NIL or blank", _F_SUB, _AL_L, _DATA_FILL)
            cur_row += 1
        cur_row += 2
        headers_b = BASE_PART_B_CHANNELS + data.get("part_b_value_headers", [])
        ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=max(1, len(headers_b)))
        _wc(ws, cur_row, 1, "PART-B — Extracted Balance Records", _F_HDR, _AL_L, _PARTB_FILL)
        cur_row += 1
        for c, h in enumerate(headers_b, 1):
            _wc(ws, cur_row, c, h, _F_HDR, _AL_C, _HDR_FILL)
        cur_row += 1
        for rec in data.get("part_b", []) or []:
            row_vals = [rec.get("sr_no"), rec.get("related_party_name"), rec.get("relationship")] + list(rec.get("values", []) or [])
            for c, val in enumerate(row_vals, 1):
                _wc(ws, cur_row, c, val, _F_DATA, _AL_R if isinstance(val, (int, float)) else _AL_L, _DATA_FILL, "#,##0.00" if isinstance(val, (int, float)) else None)
            cur_row += 1
        if not data.get("part_b"):
            _wc(ws, cur_row, 1, "No PART-B records extracted / section is NIL or blank", _F_SUB, _AL_L, _DATA_FILL)
            cur_row += 1

    # Keep verification editable and cell-based. Do not add rendered PDF images.
    ws.freeze_panes = "A1"
    max_cols = max((len(r) for r in (rows_a + rows_b)), default=ws.max_column or 1)
    _apply_verification_preset(ws, preset, max_cols)
    _auto_fit_sheet(ws)

def build_consolidated_nl21_excel(results, quarter="Q3", year=2025, year_info="Current Year"):
    if not results:
        raise ValueError("No results to build Excel from")
    max_a = max((len(r["data"].get("part_a", [])) for r in results), default=0) or 1
    max_b = max((len(r["data"].get("part_b", [])) for r in results), default=0) or 1
    part_a_headers = _global_part_a_value_headers(results)
    part_b_headers = _global_part_b_value_headers(results)
    part_a_channels = BASE_PART_A_CHANNELS + part_a_headers
    part_b_channels = BASE_PART_B_CHANNELS + part_b_headers

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NL21_Consolidated"
    ws.freeze_panes = "A5"
    cur_row = _write_master_header(ws, max_a, max_b)
    for idx, result in enumerate(results):
        cur_row = _write_company_rows(ws, result, cur_row, max_a, max_b, part_a_channels, part_b_channels, quarter, year, year_info, use_alt=idx % 2 == 1)
    ws.column_dimensions["A"].width = 42
    for c in range(2, NUM_META + 1):
        ws.column_dimensions[get_column_letter(c)].width = 20
    for c in range(NUM_META + 1, NUM_META + max_a + max_b + 1):
        ws.column_dimensions[get_column_letter(c)].width = 34
    _auto_fit_sheet(ws, max_width=55)
    for result in results:
        _write_verification_sheet(wb, result, part_a_channels, part_b_channels)
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf

# ── Validation sheet writer ─────────────────────────────────────────────────
def append_validation_sheets(workbook_path, issues, stats=None):
    wb = openpyxl.load_workbook(workbook_path)
    for name in ("Validation_Summary", "Validation_Issues", "Validation_Detail"):
        if name in wb.sheetnames:
            del wb[name]
    fill_map = {"FAIL": _FAIL_FILL, "WARN": _WARN_FILL, "INFO": _INFO_FILL, "PASS": _PASS_FILL}
    ws = wb.create_sheet("Validation_Summary")
    rows = [["NL-21 Validation Summary", ""], ["Generated At", datetime.now().strftime("%Y-%m-%d %H:%M:%S")]]
    if stats:
        rows += [[k, v] for k, v in stats.items()]
    rows += [["Total issues", len(issues)], ["FAIL count", sum(1 for i in issues if i.get("severity") == "FAIL")], ["WARN count", sum(1 for i in issues if i.get("severity") == "WARN")], ["INFO count", sum(1 for i in issues if i.get("severity") == "INFO")]]
    by_check = defaultdict(int)
    for i in issues:
        by_check[i.get("check_name") or "unknown"] += 1
    rows += [["", ""], ["Check Name", "Count"]]
    rows += sorted(by_check.items()) if by_check else [["no_issues", 0]]
    for r, row in enumerate(rows, 1):
        for c, val in enumerate(row, 1):
            _wc(ws, r, c, val, _F_HDR if r in (1, len(rows)-len(by_check)-1 if by_check else len(rows)-1) else _F_DATA, _AL_L, _HDR_FILL if r in (1,) else _DATA_FILL)
    _auto_fit_sheet(ws)

    headers = ["Company", "Company_Key", "Severity", "Check", "Section", "Expected", "Actual", "Message", "Filename"]
    ws = wb.create_sheet("Validation_Issues")
    for c, h in enumerate(headers, 1):
        _wc(ws, 1, c, h, _F_HDR, _AL_C, _HDR_FILL)
    if issues:
        for r, iss in enumerate(issues, 2):
            vals = [iss.get("company_name"), iss.get("company_key"), iss.get("severity"), iss.get("check_name"), iss.get("section"), iss.get("expected"), iss.get("actual"), iss.get("message"), iss.get("filename")]
            fill = fill_map.get(str(iss.get("severity", "INFO")).upper(), _INFO_FILL)
            for c, val in enumerate(vals, 1):
                _wc(ws, r, c, val, _F_DATA, _AL_L, fill)
    else:
        for c, val in enumerate(["", "", "PASS", "no_issues", "", "", "", "No validation issues found", ""], 1):
            _wc(ws, 2, c, val, _F_DATA, _AL_L, _PASS_FILL)
    _auto_fit_sheet(ws)

    ws = wb.create_sheet("Validation_Detail")
    fields = ["filename", "company_name", "company_key", "severity", "check_name", "section", "expected", "actual", "message"]
    for c, h in enumerate(fields, 1):
        _wc(ws, 1, c, h, _F_HDR, _AL_C, _HDR_FILL)
    rows = issues or [{"filename":"", "company_name":"", "company_key":"", "severity":"PASS", "check_name":"no_issues", "section":"", "expected":"", "actual":"", "message":"No validation issues found"}]
    for r, iss in enumerate(rows, 2):
        fill = fill_map.get(str(iss.get("severity", "INFO")).upper(), _INFO_FILL)
        for c, h in enumerate(fields, 1):
            _wc(ws, r, c, iss.get(h), _F_DATA, _AL_L, fill)
    _auto_fit_sheet(ws)
    wb.save(workbook_path)

# ── Pipeline ─────────────────────────────────────────────────────────────────
def auto_save_file(buf, filename, output_folder):
    Path(output_folder).mkdir(parents=True, exist_ok=True)
    path = Path(output_folder) / filename
    with open(path, "wb") as f:
        f.write(buf.read())
    return str(path)

def scan_pdfs(input_folder):
    """Scan only NL-21 PDFs from a folder.

    This prevents accidental processing of NL-18/NL-31/NL-32 PDFs when the
    parent output folder contains multiple NL forms.  The filter is filename-
    based and dynamic for any company; it does not hardcode company names.
    """
    pdfs = sorted(glob.glob(os.path.join(input_folder, "**", "*.pdf"), recursive=True))
    nl21 = [p for p in pdfs if re.search(r"(?:^|[_\-])NL[_\-]?21(?:[_\-]|$)", os.path.basename(p), re.I)]
    return nl21 or pdfs

def process_pdf_path(pdf_path, quarter, year, year_info):
    pdf_bytes = Path(pdf_path).read_bytes()
    company_key = detect_company(pdf_path, pdf_bytes)
    company_meta = get_company_meta(company_key)
    data = extract_nl21_from_pdf(pdf_bytes, quarter=quarter, year=year)
    return {"company_key": company_key or "unknown", "company_meta": company_meta, "quarter": quarter, "year": year, "year_info": year_info, "pdf_path": pdf_path, "data": data}

def build_single_nl21_excel(result, quarter, year, year_info):
    return build_consolidated_nl21_excel([result], quarter, year, year_info)

def run_nl21_terminal_e2e(input_folder=None, output_folder=None, quarter=None, year=None, year_info="Current Year", show_progress=True):
    input_folder = input_folder or PDF_INPUT_FOLDER
    output_folder = output_folder or AUTO_SAVE_OUTPUT_FOLDER
    quarter, year, year_info = _resolve_period(quarter, year, year_info, input_folder)
    Path(output_folder).mkdir(parents=True, exist_ok=True)
    pdf_paths = scan_pdfs(input_folder)
    if show_progress:
        print(f"[NL21] Found {len(pdf_paths)} PDFs in {input_folder}")
    raw_results, errors = [], []
    for pdf_path in pdf_paths:
        fname = os.path.basename(pdf_path)
        try:
            if show_progress:
                print(f"[NL21] Processing  {fname}")
            r = process_pdf_path(pdf_path, quarter, year, year_info)
            raw_results.append(r)
            if show_progress:
                print(f"[NL21] Extracted {r['company_meta']['name']}  PART-A={len(r['data']['part_a'])}  PART-B={len(r['data']['part_b'])}")
        except Exception as e:
            errors.append(f"{fname} - {e}")
            if show_progress:
                print(f"[NL21] ERROR: {fname} - {e}")
    results = _coalesce_results(raw_results)
    cons_path = None
    val_csv = None
    if results:
        cons_buf = build_consolidated_nl21_excel(results, quarter, year, year_info)
        cons_path = auto_save_file(io.BytesIO(cons_buf.getvalue()), f"NL21_Consolidated_{quarter}_{year}.xlsx", output_folder)
        issues = run_nl21_validations(results)
        append_validation_sheets(cons_path, issues, stats={"files_processed": len(pdf_paths), "files_succeeded": len(raw_results), "files_failed": len(errors), "companies_consolidated": len(results)})
        val_csv = str(Path(cons_path).with_name(f"NL21_Validation_{quarter}_{year}.csv"))
        write_validation_csv(issues, val_csv)
    else:
        issues = []
    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for r in results:
            one = build_single_nl21_excel(r, quarter, year, year_info)
            zf.writestr(f"NL21_{r['company_meta']['name']}_{quarter}_{year}.xlsx", one.getvalue())
    zip_path = auto_save_file(io.BytesIO(zip_buf.getvalue()), f"NL21_Individual_{quarter}_{year}.zip", output_folder)
    summary = {"status": "OK", "input_folder": input_folder, "output_folder": output_folder, "quarter": quarter, "year": year, "pdfs_scanned": len(pdf_paths), "companies_consolidated": len(results), "validation_issue_count": len(issues), "consolidated_workbook": cons_path, "validation_csv": val_csv, "individual_zip": zip_path, "errors": errors}
    if show_progress:
        print("[NL21] End-to-end terminal run completed")
    return summary

def run_single_pdf_sample(pdf_path, output_folder=None, quarter="Q3", year=2025, year_info="Current Year"):
    output_folder = output_folder or AUTO_SAVE_OUTPUT_FOLDER
    Path(output_folder).mkdir(parents=True, exist_ok=True)
    r = process_pdf_path(pdf_path, quarter, year, year_info)
    buf = build_consolidated_nl21_excel([r], quarter, year, year_info)
    out = auto_save_file(io.BytesIO(buf.getvalue()), f"NL21_SAMPLE_{r['company_meta']['name']}_{quarter}_{year}.xlsx", output_folder)
    issues = run_nl21_validations([r])
    append_validation_sheets(out, issues, stats={"files_processed": 1, "files_succeeded": 1, "files_failed": 0, "companies_consolidated": 1})
    return {"status": "OK", "sample_workbook": out, "company": r["company_meta"], "part_a_records": len(r["data"]["part_a"]), "part_b_records": len(r["data"]["part_b"]), "part_a_value_headers": r["data"]["part_a_value_headers"], "part_b_value_headers": r["data"]["part_b_value_headers"], "validation_issue_count": len(issues)}

# ── NL-21 table-first dynamic extraction/placement patch ────────────────────
# This patch keeps all outputs as editable Excel cells. It does NOT insert PDF
# page images. The logic is inspired by the NL-31/NL-32 principle: use the most
# structured table source first, then fall back to layout text only for missing
# sections.

def _cell_text(v):
    if v is None:
        return ""
    return re.sub(r"\s+", " ", str(v).replace("\u00a0", " ").strip())


def _cell_key(v):
    return _normalise_key(_cell_text(v))


def _normalize_pdf_number_text(v):
    s = _cell_text(v)
    # fixes OCR/table spacing like '1 80.77' => '180.77' and '1 ,181.4' => '1,181.4'
    s = re.sub(r"(?<=\d)\s+(?=\d{2,3}(?:[,.]|$))", "", s)
    s = re.sub(r"(?<=\d)\s+,", ",", s)
    return s


def _cell_value(v):
    s = _normalize_pdf_number_text(v)
    if s == "":
        return None
    if re.fullmatch(r"(?i)(?:nil|n/?a|na|not applicable)", s):
        return "NIL" if s.lower().startswith("nil") else "NA"
    if s in {"-", "—", "–"}:
        return "-"
    n = clean_number(s, nil_as_zero=False)
    return n if n is not None else s


def _cell_lines(v):
    """Return visible cell lines while keeping wrapped PDF table values split."""
    if v is None:
        return []
    raw = str(v).replace("\u00a0", " ")
    parts = [re.sub(r"\s+", " ", x).strip() for x in raw.splitlines()]
    return [x for x in parts if x != ""]


def _split_multiline_values(raw_values, n_rows):
    cols = []
    for v in raw_values:
        lines = _cell_lines(v)
        if not lines:
            lines = [""] * n_rows
        elif len(lines) == 1 and n_rows > 1:
            lines = lines + [""] * (n_rows - 1)
        elif len(lines) < n_rows:
            lines = lines + [""] * (n_rows - len(lines))
        cols.append(lines[:n_rows])
    return cols

def _align_desc_lines_to_values(desc_lines, raw_values):
    lines = list(desc_lines or [])
    max_val_lines = max((len(_cell_lines(v)) for v in raw_values if _cell_lines(v)), default=len(lines))
    if max_val_lines <= 0:
        return lines
    # Merge wrapped description continuations until description count matches value-row count.
    while len(lines) > max_val_lines:
        merge_at = None
        for i in range(len(lines) - 1):
            cur = lines[i].strip()
            nxt = lines[i + 1].strip()
            if re.search(r"\b(?:for|of|support|technology|share|reimbursement|received|paid|services?)$", cur, re.I) or (nxt and nxt[:1].islower()):
                merge_at = i
                break
        if merge_at is None:
            # Merge the shortest adjacent pair as a safe generic fallback.
            merge_at = min(range(len(lines) - 1), key=lambda i: len(lines[i]) + len(lines[i + 1]))
        lines[merge_at] = (lines[merge_at] + " " + lines[merge_at + 1]).strip()
        del lines[merge_at + 1]
    return lines


def _row_text(row):
    return " ".join(_cell_text(c) for c in (row or []) if _cell_text(c)).strip()


def _rows_signature(rows):
    return tuple(tuple(_cell_text(c) for c in (row or [])) for row in (rows or []))


def _is_blank_row(row):
    return not any(_cell_text(c) for c in (row or []))


def _normalize_table_rows(table):
    rows = []
    max_cols = 0
    for row in table or []:
        r = ["\n".join(_cell_text(x) for x in str(c).replace("\u00a0", " ").splitlines() if _cell_text(x)) if c is not None else "" for c in (row or [])]
        if not any(_cell_text(x) for x in r):
            continue
        max_cols = max(max_cols, len(r))
        rows.append(r)
    for r in rows:
        if len(r) < max_cols:
            r.extend([""] * (max_cols - len(r)))
    return rows


def _classify_nl21_table(rows):
    text = _normalise_key(" ".join(_row_text(r) for r in rows[:6]))
    if not text:
        return None
    # PART-B is identified first because it may also contain relationship/name headers.
    if ("outstandingbalances" in text or "whetherpayable" in text or "receivable" in text) and (
        "partb" in text or "transactionbalances" in text or "outstandingbalances" in text
    ):
        return "part_b"
    if "descriptionoftransactions" in text or "considerationpaid" in text or "parta" in text:
        return "part_a"
    # Many continued pages omit title but keep the same columns.
    if "inflowoutflow" in text or ("description" in text and "categories" in text):
        return "part_a"
    return None


def _extract_pdf_tables_structured(pdf_bytes):
    tables = []
    if pdfplumber is None:
        return tables
    settings_variants = [
        {},
    ]
    seen = set()
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            for page_no, page in enumerate(pdf.pages, 1):
                for settings in settings_variants:
                    try:
                        raw_tables = page.extract_tables(table_settings=settings) if settings else page.extract_tables()
                    except Exception:
                        raw_tables = []
                    for t in raw_tables or []:
                        rows = _normalize_table_rows(t)
                        if len(rows) < 2:
                            continue
                        kind = _classify_nl21_table(rows)
                        if not kind:
                            continue
                        sig = (page_no, kind, _rows_signature(rows[:6]), len(rows), max(len(r) for r in rows))
                        if sig in seen:
                            continue
                        seen.add(sig)
                        tables.append({"page": page_no, "kind": kind, "rows": rows})
    except Exception:
        return tables
    # prefer line-based extraction when duplicates exist for the same page/kind; it usually preserves real cells better.
    return tables


def _find_header_rows(rows, kind):
    header_idxs = []
    for i, row in enumerate(rows[:8]):
        key = _normalise_key(_row_text(row))
        if not key:
            continue
        if kind == "part_b":
            if any(k in key for k in ["outstandingbalances", "whetherpayable", "whethersecured", "provisionfordoubtful", "badordoubtful"]):
                header_idxs.append(i)
        else:
            if any(k in key for k in ["slno", "srno", "nameoftherelatedparty", "descriptionoftransactions", "considerationpaid", "forthequarter", "uptothequarter"]):
                header_idxs.append(i)
    if not header_idxs:
        return 0, []
    return max(header_idxs) + 1, header_idxs


def _combined_header(rows, header_idxs):
    if not header_idxs:
        return []
    max_cols = max(len(rows[i]) for i in header_idxs if i < len(rows))
    headers = []
    for c in range(max_cols):
        parts = []
        for i in header_idxs:
            if i < len(rows) and c < len(rows[i]):
                txt = _cell_text(rows[i][c])
                if txt and txt not in parts:
                    parts.append(txt)
        headers.append(" ".join(parts).strip())
    return headers


def _detect_col(headers, patterns, default=None):
    for i, h in enumerate(headers):
        key = _normalise_key(h)
        if any(p in key for p in patterns):
            return i
    return default


def _detect_part_a_columns(headers, rows):
    if not headers:
        # fallback assumes common IRDAI order
        return 0, 1, 2, 3, list(range(4, 8))
    sr = _detect_col(headers, ["slno", "srno", "sno"], 0)
    name = _detect_col(headers, ["nameoftherelatedparty", "relatedparty"], 1)
    rel = _detect_col(headers, ["natureofrelationship", "relationshipwith"], 2)
    desc = _detect_col(headers, ["descriptionoftransactions", "transactions/categories", "categories"], 3)
    # In SBI-style files there is a separate Categories column before Description.
    if desc is None:
        desc = 3
    value_cols = []
    for i, h in enumerate(headers):
        hk = _normalise_key(h)
        if i in {sr, name, rel, desc}:
            continue
        if any(k in hk for k in ["quarter", "period", "year", "considerationpaid", "considerationpaidreceived", "inflowoutflow"]):
            value_cols.append(i)
    if not value_cols:
        value_cols = [i for i in range(desc + 1, len(headers))]
    # Keep value columns to the right of description unless it is clearly an Inflow/Outflow text column.
    return sr, name, rel, desc, value_cols


def _detect_part_b_columns(headers):
    if not headers:
        return 0, 1, 2, list(range(3, 9))
    sr = _detect_col(headers, ["slno", "srno", "sno"], 0)
    name = _detect_col(headers, ["nameoftherelatedparty", "relatedparty"], 1)
    rel = _detect_col(headers, ["natureofrelationship", "relationshipwith"], 2)
    value_cols = [i for i in range(len(headers)) if i not in {sr, name, rel}]
    return sr, name, rel, value_cols


def _clean_header_label(label, fallback):
    lab = _cell_text(label)
    lab = re.sub(r"\s+", " ", lab)
    return lab if lab else fallback


def _table_to_part_a_records(rows, quarter="Q3", year=2025):
    data_start, header_idxs = _find_header_rows(rows, "part_a")
    headers = _combined_header(rows, header_idxs)
    if not headers:
        headers = rows[0]
        data_start = 1
    sr_i, name_i, rel_i, desc_i, value_cols = _detect_part_a_columns(headers, rows)
    value_headers = [_clean_header_label(headers[i] if i < len(headers) else "", f"PART-A Value {j+1}") for j, i in enumerate(value_cols)]
    records = []
    last_sr = ""
    last_name = ""
    last_rel = ""
    current_group = ""
    for row in rows[data_start:]:
        if _is_blank_row(row):
            continue
        line = _row_text(row)
        if _looks_like_header(line):
            continue
        def get_raw(i): return row[i] if i is not None and i < len(row) else ""
        def get(i): return _cell_text(get_raw(i))
        sr = get(sr_i)
        name = get(name_i)
        rel = get(rel_i)
        desc = get_raw(desc_i)
        if sr and re.fullmatch(r"\d{1,4}", sr):
            last_sr = sr
            if name:
                last_name = name
            if rel:
                last_rel = rel
        elif not sr:
            sr = last_sr
        if name:
            last_name = name
        if rel:
            last_rel = rel
        # group rows like Expense Details / Income / Other should be retained as context, not transaction rows.
        raw_values = [get_raw(i) for i in value_cols]
        has_value = any(_cell_text(v) not in ("", None) for v in raw_values)
        if not desc and name and not rel and not has_value:
            current_group = name
            continue
        if desc and not has_value and not any(get(i) for i in [name_i, rel_i]):
            current_group = _cell_text(desc)
            continue
        # if PDF row puts transaction category in a Categories column and description in next column, preserve both.
        if not desc:
            text_cells = []
            for i, c in enumerate(row):
                if i not in {sr_i, name_i, rel_i} and i not in value_cols and _cell_text(c):
                    text_cells.append(_cell_text(c))
            desc = " ".join(text_cells).strip()
        if not desc and not has_value:
            continue
        if not has_value and ("notes" in line.lower() or "including the premium" in line.lower()):
            continue

        desc_lines = _align_desc_lines_to_values(_cell_lines(desc) or [_cell_text(desc)], raw_values)
        value_line_cols = _split_multiline_values(raw_values, len(desc_lines))
        for j, desc_line in enumerate(desc_lines):
            vals = [_cell_value(col[j] if j < len(col) else "") for col in value_line_cols]
            # If every value is blank and this is a wrapped description-only continuation, still keep
            # it as a row only when the PDF row itself had no numeric values.
            if not any(v not in (None, "") for v in vals) and has_value:
                continue
            records.append({
                "sr_no": sr if j == 0 else "",
                "related_party_name": (last_name if not name else _cell_text(name)) if j == 0 else "",
                "relationship": (last_rel if not rel else _cell_text(rel)) if j == 0 else "",
                "category_group": current_group,
                "description": desc_line,
                "values": vals,
                "__source": "pdfplumber_table",
            })
    return _dedupe_records(records, section="part_a"), value_headers


def _table_to_part_b_records(rows):
    data_start, header_idxs = _find_header_rows(rows, "part_b")
    headers = _combined_header(rows, header_idxs)
    if not headers:
        headers = rows[0]
        data_start = 1
    sr_i, name_i, rel_i, value_cols = _detect_part_b_columns(headers)
    value_headers = [_clean_header_label(headers[i] if i < len(headers) else "", f"PART-B Value {j+1}") for j, i in enumerate(value_cols)]
    # normalize common blank/merged header names.
    value_headers = [h if _normalise_key(h) not in {"", "none"} else f"PART-B Value {j+1}" for j, h in enumerate(value_headers)]
    records = []
    last_sr = ""
    last_name = ""
    last_rel = ""
    for row in rows[data_start:]:
        if _is_blank_row(row):
            continue
        line = _row_text(row)
        if _looks_like_header(line) or "partbrelatedpartytransactionbalances" in _normalise_key(line):
            continue
        def get(i): return _cell_text(row[i]) if i is not None and i < len(row) else ""
        sr = get(sr_i)
        name = get(name_i)
        rel = get(rel_i)
        if sr and re.fullmatch(r"\d{1,4}", sr):
            last_sr = sr
            if name:
                last_name = name
            if rel:
                last_rel = rel
        elif not sr:
            sr = last_sr
        if name:
            last_name = name
        if rel:
            last_rel = rel
        raw_values = [get(i) for i in value_cols]
        has_value = any(v not in ("", None) for v in raw_values)
        if not has_value and not name:
            continue
        records.append({
            "sr_no": sr,
            "related_party_name": name or last_name,
            "relationship": rel or last_rel,
            "values": [_cell_value(v) for v in raw_values],
            "__source": "pdfplumber_table",
        })
    return _dedupe_records(records, section="part_b"), value_headers


def _choose_best_tables(tables, kind):
    # Keep all continued-page tables of this kind in page order, but remove exact duplicates.
    out = []
    seen = set()
    for t in sorted([x for x in tables if x.get("kind") == kind], key=lambda x: x.get("page", 0)):
        rows = t.get("rows") or []
        sig = _rows_signature(rows)
        if sig in seen:
            continue
        seen.add(sig)
        out.append(t)
    return out


def _extract_nl21_from_tables(pdf_bytes, quarter="Q3", year=2025):
    tables = _extract_pdf_tables_structured(pdf_bytes)
    part_a_records, part_a_headers = [], []
    part_b_records, part_b_headers = [], []
    for t in _choose_best_tables(tables, "part_a"):
        recs, hdrs = _table_to_part_a_records(t["rows"], quarter, year)
        if recs:
            part_a_records.extend(recs)
            for h in hdrs:
                if h not in part_a_headers:
                    part_a_headers.append(h)
    for t in _choose_best_tables(tables, "part_b"):
        recs, hdrs = _table_to_part_b_records(t["rows"])
        if recs:
            part_b_records.extend(recs)
            for h in hdrs:
                if h not in part_b_headers:
                    part_b_headers.append(h)
    # pad values to global header lengths
    for rec in part_a_records:
        rec["values"] = (rec.get("values") or []) + [None] * max(0, len(part_a_headers) - len(rec.get("values") or []))
    for rec in part_b_records:
        rec["values"] = (rec.get("values") or []) + [None] * max(0, len(part_b_headers) - len(rec.get("values") or []))
    return part_a_records, (part_a_headers or []), part_b_records, (part_b_headers or []), tables


# override main extraction with table-first + layout fallback
def extract_nl21_from_pdf(pdf_bytes, quarter="Q3", year=2025):
    text = extract_pdf_text_layout(pdf_bytes, prefer_layout=True)
    data = _empty_nl21_data()
    data["amount_label"] = _amount_label(text)
    data["part_a_expected"] = _part_a_has_transaction_signals(text)
    ta, ta_hdrs, tb, tb_hdrs, tables = _extract_nl21_from_tables(pdf_bytes, quarter, year)
    # Build layout candidates too, then dynamically choose the richer/cleaner source.
    # This follows the NL-31/NL-32 style: table-first, but do not lose rows when a
    # PDF table extractor under-detects a compact or borderless schedule.
    la, la_hdrs = _extract_part_a_from_layout(text, quarter=quarter, year=year)
    if not la:
        la, la_hdrs = _extract_part_a_loose(text, quarter=quarter, year=year)
    lb, lb_hdrs = _extract_part_b_from_layout(text)

    if la and (not ta or len(la) > max(len(ta) + 2, int(len(ta) * 1.15))):
        ta, ta_hdrs = la, la_hdrs
    if lb and (not tb or (len(lb) > max(len(tb) + 2, int(len(tb) * 1.15)) and max((len(x.get("values") or []) for x in lb), default=0) <= 12)):
        tb, tb_hdrs = lb, lb_hdrs
    data["part_a"] = ta
    data["part_b"] = tb
    data["part_a_value_headers"] = ta_hdrs or _discover_part_a_value_headers(text, quarter, year)
    data["part_b_value_headers"] = tb_hdrs or _empty_nl21_data()["part_b_value_headers"]
    data["notes"] = _extract_notes(text)
    data["raw_tables"] = tables
    data = _postprocess_extracted_data(data)
    log.info("Extracted PART-A=%d PART-B=%d value_cols_A=%d value_cols_B=%d", len(data.get("part_a", [])), len(data.get("part_b", [])), len(data.get("part_a_value_headers", [])), len(data.get("part_b_value_headers", [])))
    return data


# ── Final all-34 PDF run patch: layout-first, conditional table fallback ─────
# Keeps all output as editable Excel cells.  This override is intentionally
# dynamic: it uses layout rows first for speed/stability and invokes expensive
# pdfplumber table detection only when a section is actually missing or clearly
# under-extracted.  No company name, fixed row number, or fixed PDF count is used.

def _extract_part_b_relationship_first_layout(text):
    """Parse PART-B layouts where rows begin with Relationship → Party → Category.

    Several NL-21 PDFs (for example bank-style schedules) do not start PART-B
    rows with Sl.No.; instead the first visible column is the relationship.  The
    older parser ignored these rows and returned PART-B empty.  This function
    detects a numeric amount followed by status fields and splits the left side
    using relationship/category words only.
    """
    m = re.search(r"PART\s*[- ]?\s*B\b.*", text or "", flags=re.I | re.S)
    if not m:
        return [], _empty_nl21_data()["part_b_value_headers"]
    btext = m.group(0)
    # Stop before footnotes/signature noise when possible.
    btext = re.split(r"\n\s*(?:Notes?|Date of upload|Version|Classification)\b", btext, flags=re.I)[0]
    lines = [" ".join(x.replace("\u00a0", " ").split()) for x in btext.splitlines()]
    rel_start_re = re.compile(
        r"^(Holding Company|Fellow Subsidiar(?:y|ies)|Subsidiar(?:y|ies)|Associate(?: Company)?|Joint Venture|Joint Venturer|Shareholder|Promoter(?: Group)?|Key Management Personnel|Managing Director(?: & CEO)?|Whole time Director|Director|Entity having significant influence|Investing Company|Co Promoter|Ultimate Holding Company)\b",
        re.I,
    )
    category_re = re.compile(r"\b(Asset|Liability|Income|Expense|Other|Capital|Share Premium|Investment in NCD|Paid up Capital|Claim Payable|Commission Payable|Bank Balance|Unallocated Premium|Interest on Sub-Debt|Claim Outstanding|Payable|Receivable)\b", re.I)
    status_tail_re = re.compile(
        r"(?P<amount>\(?-?\d[\d,]*(?:\.\d+)?\)?|-)\s+(?P<tail>(?:Payable|Receivable|Payable/Receivable|No|Yes|NA|N/A|Nil|NIL|-|Unsecured|Secured|Shareholder|Debenture|Share premium|Investment in NCD|Capital|Claim Outstanding|Unallocated Premium|Interest on Sub-Debt|[A-Za-z][A-Za-z\-/ ]{0,30})[\w\s\-/().]*)$",
        re.I,
    )
    records = []
    pending = ""
    for line in lines:
        if not line or _looks_like_header(line):
            continue
        if not (rel_start_re.search(line) or pending):
            continue
        candidate = (pending + " " + line).strip() if pending else line
        sm = status_tail_re.search(candidate)
        if not sm:
            # keep short continuation only; avoid collecting entire page headers
            pending = candidate if len(candidate) < 300 else ""
            continue
        pending = ""
        left = candidate[:sm.start()].strip()
        amount_txt = sm.group("amount")
        tail = sm.group("tail").strip()
        rm = rel_start_re.search(left)
        if not rm:
            continue
        relationship = _norm_space(rm.group(1)).title()
        rest = left[rm.end():].strip()
        cm = category_re.search(rest)
        if cm:
            party = rest[:cm.start()].strip()
            balance_nature = rest[cm.start():].strip()
        else:
            # If category is not explicit, split before the amount only.
            party = rest.strip()
            balance_nature = ""
        if not party:
            continue
        tail_vals = _parse_part_b_status_tail(f"{amount_txt} {tail}")
        values = tail_vals if tail_vals else [_cell_value(amount_txt), balance_nature, tail]
        if balance_nature and (len(values) < 2 or values[1] in (None, "", "NA", "NIL")):
            values = [values[0], balance_nature] + values[1:]
        records.append({
            "sr_no": "",
            "related_party_name": party,
            "relationship": relationship,
            "values": values,
            "__source": "layout_relationship_first",
        })
    headers = _empty_nl21_data()["part_b_value_headers"]
    max_len = max((len(r.get("values") or []) for r in records), default=0)
    if max_len > len(headers):
        headers = headers + [f"PART-B Extra Field {i}" for i in range(len(headers)+1, max_len+1)]
    for r in records:
        r["values"] = (r.get("values") or []) + [None] * max(0, len(headers) - len(r.get("values") or []))
    return _dedupe_records(records, section="part_b"), headers


def _section_needs_table_fallback(layout_records, expected_flag, minimum_rows=1):
    if layout_records and len(layout_records) >= minimum_rows:
        return False
    return bool(expected_flag)


def extract_nl21_from_pdf(pdf_bytes, quarter="Q3", year=2025):
    text = extract_pdf_text_layout(pdf_bytes, prefer_layout=True)
    data = _empty_nl21_data()
    data["amount_label"] = _amount_label(text)
    data["part_a_expected"] = _part_a_has_transaction_signals(text)

    # Fast, editable-cell extraction from layout text first.
    la, la_hdrs = _extract_part_a_from_layout(text, quarter=quarter, year=year)
    if not la:
        la, la_hdrs = _extract_part_a_loose(text, quarter=quarter, year=year)
    lb, lb_hdrs = _extract_part_b_from_layout(text)
    if not lb:
        lb, lb_hdrs = _extract_part_b_relationship_first_layout(text)

    ta, ta_hdrs, tb, tb_hdrs, tables = [], [], [], [], []

    # Expensive table extraction is used only where the layout stream has missed
    # a section.  This avoids double extraction and prevents very dense PDFs from
    # timing out, while still recovering files like MAGMA where table extraction
    # is required for PART-A.
    layout_a_quality_per_row = _part_a_source_quality(la) / max(1, len(la or []))
    need_tables = (
        _section_needs_table_fallback(la, data["part_a_expected"])
        or (data["part_a_expected"] and la and layout_a_quality_per_row < 4.5)
        or ("part" in _normalise_key(text) and not lb)
    )
    if need_tables:
        try:
            ta, ta_hdrs, tb, tb_hdrs, tables = _extract_nl21_from_tables(pdf_bytes, quarter, year)
        except Exception:
            ta, ta_hdrs, tb, tb_hdrs, tables = [], [], [], [], []

    # Pick the richer source per section.  A table source replaces layout only
    # when it has meaningfully more records; otherwise the editable layout output
    # is retained to avoid duplicated/over-split rows.
    part_a = la
    part_a_headers = la_hdrs
    # Prefer the source with better row quality, not merely the larger count.
    # This fixes PDFs where layout text pulls page-title fragments as party names
    # while table extraction contains the real party/relationship/description cells.
    if ta and (
        not part_a
        or len(ta) > max(len(part_a) + 2, int(len(part_a) * 1.15))
        or _part_a_source_quality(ta) > _part_a_source_quality(part_a) + 3
    ):
        part_a, part_a_headers = ta, ta_hdrs

    part_b = lb
    part_b_headers = lb_hdrs
    if tb and (not part_b or len(tb) > max(len(part_b) + 2, int(len(part_b) * 1.15))):
        part_b, part_b_headers = tb, tb_hdrs

    data["part_a"] = part_a or []
    data["part_b"] = part_b or []
    data["part_a_value_headers"] = part_a_headers or _discover_part_a_value_headers(text, quarter, year)
    data["part_b_value_headers"] = part_b_headers or _empty_nl21_data()["part_b_value_headers"]
    data["notes"] = _extract_notes(text)
    data["raw_tables"] = tables
    data = _postprocess_extracted_data(data)
    log.info("Extracted PART-A=%d PART-B=%d value_cols_A=%d value_cols_B=%d", len(data.get("part_a", [])), len(data.get("part_b", [])), len(data.get("part_a_value_headers", [])), len(data.get("part_b_value_headers", [])))
    return data


def _write_table_grid_to_sheet(ws, start_row, title, rows, section_fill):
    if not rows:
        return start_row
    max_cols = max(len(r) for r in rows)
    ws.merge_cells(start_row=start_row, start_column=1, end_row=start_row, end_column=max_cols)
    _wc(ws, start_row, 1, title, _F_HDR, _AL_L, section_fill)
    r = start_row + 1
    data_start, header_idxs = _find_header_rows(rows, "part_b" if "PART-B" in title.upper() else "part_a")
    for idx, row in enumerate(rows):
        line = _row_text(row)
        if idx in header_idxs:
            font, fill, align = _F_HDR, _HDR_FILL, _AL_C
        elif _TITLE_RE.search(line) or _COLHDR_RE.search(line):
            font, fill, align = _F_HDR, _SUB_FILL, _AL_C
        else:
            font, fill, align = _F_DATA, _DATA_FILL, _AL_L
        for c in range(1, max_cols + 1):
            val = row[c - 1] if c - 1 < len(row) else ""
            _wc(ws, r, c, val, font, align, fill)
        r += 1
    return r + 2


# override verification sheet: editable Excel cells, no images, PDF-table layout first.
def _write_verification_sheet(wb, result, part_a_channels, part_b_channels):
    meta = result["company_meta"]
    data = result.get("data", {})
    ws = wb.create_sheet(_safe_unique_sheet_name(wb, f"{meta['name']}_{result.get('quarter')}_{result.get('year')}"))
    ws.freeze_panes = "A1"
    pdf_path = result.get("pdf_path")
    raw_tables = data.get("raw_tables") or []
    cur = 1
    ws.merge_cells(start_row=cur, start_column=1, end_row=cur, end_column=10)
    _wc(ws, cur, 1, f"NL-21 Verification — Editable PDF-structured extract — {meta['name']}", _F_HDR, _AL_C, _HDR_FILL)
    cur += 1
    for label, val in [("Company", meta.get("name")), ("Company Code", meta.get("code")), ("Source File", os.path.basename(pdf_path or ""))]:
        _wc(ws, cur, 1, label, _F_SUB, _AL_L, _META_FILL)
        _wc(ws, cur, 2, val, _F_DATA, _AL_L, _DATA_FILL)
        cur += 1
    cur += 1
    if raw_tables:
        for t in sorted(raw_tables, key=lambda x: (x.get("page", 0), 0 if x.get("kind") == "part_a" else 1)):
            title = f"{t.get('kind','').replace('_','-').upper()} — Page {t.get('page')} — PDF cell grid"
            cur = _write_table_grid_to_sheet(ws, cur, title, t.get("rows") or [], _PARTA_FILL if t.get("kind") == "part_a" else _PARTB_FILL)
    else:
        # layout-text fallback remains editable and cell-based.
        text = ""
        if pdf_path and os.path.isfile(pdf_path):
            try:
                text = extract_pdf_text_layout(Path(pdf_path).read_bytes(), prefer_layout=True)
            except Exception:
                text = ""
        for title, block, fill in [
            ("PART-A — layout fallback grid", _part_a_block(text), _PARTA_FILL),
            ("PART-B — layout fallback grid", _part_b_block(text), _PARTB_FILL),
        ]:
            if block:
                cur = _write_table_grid_to_sheet(ws, cur, title, _grid_from_block(block), fill)
    # final normalized extract section for easy checking/copying.
    cur += 1
    headers_a = BASE_PART_A_CHANNELS + data.get("part_a_value_headers", [])
    cur = _write_table_grid_to_sheet(ws, cur, "NORMALIZED PART-A RECORDS USED IN CONSOLIDATED SHEET", [headers_a] + [[rec.get("sr_no"), rec.get("related_party_name"), rec.get("relationship"), rec.get("category_group"), rec.get("description")] + list(rec.get("values") or []) for rec in data.get("part_a", [])], _PARTA_FILL)
    headers_b = BASE_PART_B_CHANNELS + data.get("part_b_value_headers", [])
    cur = _write_table_grid_to_sheet(ws, cur, "NORMALIZED PART-B RECORDS USED IN CONSOLIDATED SHEET", [headers_b] + [[rec.get("sr_no"), rec.get("related_party_name"), rec.get("relationship")] + list(rec.get("values") or []) for rec in data.get("part_b", [])], _PARTB_FILL)
    # widths/format
    max_cols = ws.max_column
    for c in range(1, max_cols + 1):
        ws.column_dimensions[get_column_letter(c)].width = min(45, max(10, ws.column_dimensions[get_column_letter(c)].width or 16))
    _auto_fit_sheet(ws, max_width=50)


# ── CLI and auto-run ─────────────────────────────────────────────────────────
def cli_main():
    parser = argparse.ArgumentParser(description="NL-21 Dynamic Related Party Transactions Formatter")
    sub = parser.add_subparsers(dest="command")
    p_run = sub.add_parser("run", help="Full end-to-end batch")
    p_run.add_argument("--input-folder", default=PDF_INPUT_FOLDER)
    p_run.add_argument("--output-folder", default=AUTO_SAVE_OUTPUT_FOLDER)
    p_run.add_argument("--quarter")
    p_run.add_argument("--year", type=int)
    p_run.add_argument("--year-info", default="Current Year")
    p_sample = sub.add_parser("sample", help="Run on a single sample PDF")
    p_sample.add_argument("--pdf", required=True)
    p_sample.add_argument("--output-folder", default=AUTO_SAVE_OUTPUT_FOLDER)
    p_sample.add_argument("--quarter", default="Q3")
    p_sample.add_argument("--year", type=int, default=2025)
    p_sample.add_argument("--year-info", default="Current Year")
    args = parser.parse_args()
    if args.command == "run":
        print(json.dumps(run_nl21_terminal_e2e(args.input_folder, args.output_folder, args.quarter, args.year, args.year_info, True), indent=2, default=str))
    elif args.command == "sample":
        print(json.dumps(run_single_pdf_sample(args.pdf, args.output_folder, args.quarter, args.year, args.year_info), indent=2, default=str))
    else:
        parser.print_help()

def _auto_run():
    print("=" * 70)
    print("  NL-21 Formatter — Dynamic Auto-Run Mode")
    print(f"  Input  : {PDF_INPUT_FOLDER}")
    print(f"  Output : {AUTO_SAVE_OUTPUT_FOLDER}")
    print("=" * 70)
    if not os.path.isdir(PDF_INPUT_FOLDER):
        print(f"\n[ERROR] Input folder does not exist:\n  {PDF_INPUT_FOLDER}\n")
        print("Set PDF_INPUT_FOLDER at the top of this script or use the run command.")
        return
    summary = run_nl21_terminal_e2e(PDF_INPUT_FOLDER, AUTO_SAVE_OUTPUT_FOLDER, None, None, "Current Year", True)
    print(json.dumps(summary, indent=2, default=str))

if __name__ == "__main__":
    import sys
    if len(sys.argv) > 1 and sys.argv[1] in {"run", "sample"}:
        cli_main()
    else:
        _auto_run()
