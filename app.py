"""
Academic Operations Portal — v4.0 Enterprise Python Edition (Streamlit)
-----------------------------------------------------------------------
Cumulative Production Build (v4.0):
1. Executive Branding: Academic Operations led by Dr. Sandeep Shrivastava (Associate Director)
   with upGrad Crimson (#E51937) & Executive Obsidian (#111827) high-contrast design tokens
2. Credential-Verified 6-Digit SMTP OTP & Institutional SSO Login Gateway with RBAC
3. Multi-Format & Multi-Page Calendar Upload & Fuzzy Date Resolver:
   - Supports PDF, DOCX/DOC (paragraphs + tables), XLSX/XLS, CSV, TXT, Images (OCR), ZIP, and Google Drive/Sheets links
   - Fuzzy Date Resolver handles month ranges ("Oct to Nov"), ordinals ("31st Dec"), and relative weeks ("Last week of Dec")
   - Auto-registers newly detected universities & pre-seeds Central University of Tamil Nadu (CUTN)
4. Office Setup, Custom Departments & Master CC Bank (2–5 CC Rules per Department)
5. University Alliance Partners & Automated 5-Working-Day Reminder Cadence + Provisional YTBP Baseline Generator
6. Personalized SLA Commitment Emails with Reporting Manager CC + Dynamic Department Workboards
7. HOD Outcome Date Extraction (In Advance / On Time / Delayed) & Central Depository CSV/HTML Exports
"""

import io
import os
import re
import random
import zipfile
import smtplib
from email.message import EmailMessage
from datetime import datetime, date, timedelta
import pandas as pd
import requests
import streamlit as st

try:
    from pypdf import PdfReader
except ImportError:
    PdfReader = None

try:
    import docx
except ImportError:
    docx = None

try:
    from PIL import Image, ImageSequence
except ImportError:
    Image = None
    ImageSequence = None

try:
    import pytesseract
except ImportError:
    pytesseract = None

# ============================================================================
# PAGE CONFIG & CLEAN INTERACTIVE STYLING
# ============================================================================
st.set_page_config(
    page_title="Multi-University Academic Operations & Depository (v4.0)",
    page_icon="🎓",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
    <style>
        @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&family=JetBrains+Mono:wght@400;600&display=swap');

        html, body, [class*="css"], .stApp {
            font-family: 'Plus Jakarta Sans', -apple-system, BlinkMacSystemFont, sans-serif !important;
        }
        code, pre, .stCode {
            font-family: 'JetBrains Mono', monospace !important;
        }
        .stApp {
            background-color: var(--background-color);
            color: var(--text-color);
        }
        section[data-testid="stSidebar"] {
            background: #111827;
            border-right: 1px solid #1f2937;
        }
        section[data-testid="stSidebar"] * {
            color: #F9FAFB !important;
        }
        section[data-testid="stSidebar"] code {
            background-color: rgba(255, 255, 255, 0.12) !important;
            color: #FDE68A !important;
            padding: 2px 6px !important;
            border-radius: 5px !important;
        }
        .sidebar-role-badge {
            background: rgba(229, 25, 55, 0.18);
            border: 1px solid #E51937;
            color: #FFFFFF !important;
            padding: 0.55rem 0.85rem;
            border-radius: 10px;
            font-weight: 700;
            font-size: 0.88rem;
            margin: 0.35rem 0 0.65rem 0;
            letter-spacing: 0.01em;
        }
        section[data-testid="stSidebar"] .stButton button {
            background-color: rgba(255, 255, 255, 0.08) !important;
            border: 1px solid rgba(255, 255, 255, 0.16) !important;
            color: #ffffff !important;
            border-radius: 10px !important;
        }
        section[data-testid="stSidebar"] .stButton button:hover {
            background-color: rgba(229, 25, 55, 0.28) !important;
            border-color: #E51937 !important;
        }
        .main-header {
            background: linear-gradient(135deg, #111827 0%, #1f2937 100%);
            color: #FFFFFF !important;
            padding: 1.35rem 1.75rem;
            border-radius: 16px;
            margin-bottom: 1rem;
            box-shadow: 0 10px 25px -5px rgba(17, 24, 39, 0.28);
            border: 1px solid #374151;
            border-bottom: 4px solid #E51937;
        }
        .main-header h2 {
            margin: 0;
            font-size: 1.45rem;
            font-weight: 800;
            letter-spacing: -0.02em;
            color: #FFFFFF !important;
        }
        .main-header p, .main-header strong {
            margin: 0.35rem 0 0 0;
            font-size: 0.85rem;
            color: #F3F4F6 !important;
        }
        div[data-testid="stMetric"] {
            background-color: var(--secondary-background-color) !important;
            border: 1px solid rgba(128, 128, 128, 0.25) !important;
            border-top: 3px solid #E51937 !important;
            border-radius: 14px;
            padding: 0.85rem 1rem;
            box-shadow: 0 2px 6px rgba(17, 24, 39, 0.08);
        }
        div[data-testid="stMetricLabel"] p,
        div[data-testid="stMetricLabel"] label {
            color: var(--text-color) !important;
            opacity: 0.85;
        }
        div[data-testid="stMetricValue"] {
            font-weight: 800 !important;
            color: var(--text-color) !important;
        }
        .stButton > button[kind="primary"] {
            background-color: #E51937 !important;
            border-color: #E51937 !important;
            color: #FFFFFF !important;
        }
        .stButton > button[kind="primary"]:hover {
            background-color: #C8102E !important;
            border-color: #C8102E !important;
        }
        .stButton > button {
            border-radius: 10px !important;
            font-weight: 600 !important;
            transition: all 0.15s ease-in-out;
        }
        div[data-testid="stWidgetLabel"] p {
            white-space: nowrap !important;
            overflow: hidden !important;
            text-overflow: ellipsis !important;
            font-size: 0.84rem !important;
            line-height: 1.35 !important;
        }
        .badge-advance { background:#dcfce7; color:#166534; padding:3px 10px; border-radius:999px; font-weight:700; font-size:0.75rem; }
        .badge-ontime  { background:#ccfbf1; color:#115e59; padding:3px 10px; border-radius:999px; font-weight:700; font-size:0.75rem; }
        .badge-delayed { background:#ffe4e6; color:#9f1239; padding:3px 10px; border-radius:999px; font-weight:700; font-size:0.75rem; }
        .card-box {
            background-color: var(--secondary-background-color);
            color: var(--text-color);
            border: 1px solid rgba(128, 128, 128, 0.25);
            border-radius: 14px;
            padding: 1.1rem;
            margin-bottom: 0.85rem;
            box-shadow: 0 2px 8px rgba(15, 23, 42, 0.05);
        }
        .footer-nav-status {
            text-align: center;
            color: var(--text-color);
            opacity: 0.8;
            font-size: 0.85rem;
            padding-top: 0.45rem;
        }
    </style>
    """,
    unsafe_allow_html=True,
)

# ============================================================================
# ROLE-BASED ACCESS CONTROL (RBAC) DEFINITIONS
# ============================================================================
ROLE_PERMISSIONS = {
    "ADMIN_PORTAL_MANAGER": {
        "label": "Associate Director",
        "can_upload_calendar": True,
        "can_add_university": True,
        "can_edit_all_depts": True,
        "can_approve_reports": True,
        "can_manage_users": True,
        "allowed_departments": ["Admin Portal", "LMS Operations", "Online Session Dept", "Exam Department"],
        "description": "Full governance access across all universities, calendar ingestion, Office Setup & all departments.",
    },
    "LMS_MANAGER": {
        "label": "LMS Manager",
        "can_upload_calendar": False,
        "can_add_university": False,
        "can_edit_all_depts": False,
        "can_approve_reports": False,
        "can_manage_users": False,
        "allowed_departments": ["LMS Operations"],
        "description": "Manages 48-hr LMS access SLAs, self-learning content upload & assignment portals.",
    },
    "SESSION_MANAGER": {
        "label": "Online Session Manager",
        "can_upload_calendar": False,
        "can_add_university": False,
        "can_edit_all_depts": False,
        "can_approve_reports": False,
        "can_manage_users": False,
        "allowed_departments": ["Online Session Dept"],
        "description": "Plans PCP live sessions, orientation webinars, faculty rostering & discussion forums.",
    },
    "EXAM_MANAGER": {
        "label": "Exam Manager",
        "can_upload_calendar": False,
        "can_add_university": False,
        "can_edit_all_depts": False,
        "can_approve_reports": True,
        "can_manage_users": False,
        "allowed_departments": ["Exam Department"],
        "description": "Plans CIA cutoffs, mock tests, term-end exam schedules, proctoring & result releases.",
    },
    "AUDITOR": {
        "label": "Academic Auditor",
        "can_upload_calendar": False,
        "can_add_university": False,
        "can_edit_all_depts": False,
        "can_approve_reports": True,
        "can_manage_users": False,
        "allowed_departments": [],
        "description": "Read-only governance oversight with full CSV & Audit Summary export permissions.",
    },
}

ALL_STATUS_OPTIONS = [
    "YTBP",
    "NYP",
    "Planned",
    "In Progress",
    "Action Required",
    "Completed",
    "Closed / Verified",
    "Delayed",
]

CATEGORIES = [
    "Orientation & Onboarding",
    "LMS Provisioning & Content",
    "Live Online Sessions / PCP",
    "Bridge / Intermediate Activity",
    "Internal Marks / CIA / Assignments",
    "Mock Tests & Exam Prep",
    "Term-End Examinations",
    "Results & Progression",
]


# ============================================================================
# HELPER FUNCTIONS: OUTCOME DATE PARSER & MULTI-FORMAT EXTRACTOR
# ============================================================================
def parse_outcome_date_and_variance(raw_text: str, planned_end_date_str: str):
    """Parses multi-format completion dates from HOD outcome remarks and classifies SLA timeliness."""
    text = (raw_text or "").strip()
    if not text:
        return None

    months_map = {
        "jan": 1, "january": 1,
        "feb": 2, "february": 2,
        "mar": 3, "march": 3,
        "apr": 4, "april": 4,
        "may": 5,
        "jun": 6, "june": 6,
        "jul": 7, "july": 7,
        "aug": 8, "august": 8,
        "sep": 9, "sept": 9, "september": 9,
        "oct": 10, "october": 10,
        "nov": 11, "november": 11,
        "dec": 12, "december": 12,
    }

    extracted_dt = None
    is_month_only = False

    def norm_year(y_str: str) -> int:
        y = int(y_str)
        return 2000 + y if y < 100 else y

    iso_match = re.search(r"(\d{4})[-/](\d{1,2})[-/](\d{1,2})", text)
    dmy_text_match = re.search(
        r"(\d{1,2})(?:st|nd|rd|th)?[\s,-]+(Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|Jun(?:e)?|Jul(?:y)?|Aug(?:ust)?|Sep(?:t|tember)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)[,\s-]+(\d{2,4})",
        text,
        re.IGNORECASE,
    )
    mdy_text_match = re.search(
        r"(Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|Jun(?:e)?|Jul(?:y)?|Aug(?:ust)?|Sep(?:t|tember)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)\s+(\d{1,2})(?:st|nd|rd|th)?,?\s+(\d{2,4})",
        text,
        re.IGNORECASE,
    )
    dmy_num_match = re.search(r"(\d{1,2})[/.-](\d{1,2})[/.-](\d{2,4})", text)
    my_text_match = re.search(
        r"(Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|Jun(?:e)?|Jul(?:y)?|Aug(?:ust)?|Sep(?:t|tember)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)[\s,-]+(\d{4})",
        text,
        re.IGNORECASE,
    )

    try:
        if iso_match:
            extracted_dt = date(norm_year(iso_match.group(1)), int(iso_match.group(2)), int(iso_match.group(3)))
        elif dmy_text_match:
            extracted_dt = date(
                norm_year(dmy_text_match.group(3)),
                months_map[dmy_text_match.group(2).lower()],
                int(dmy_text_match.group(1)),
            )
        elif mdy_text_match:
            extracted_dt = date(
                norm_year(mdy_text_match.group(3)),
                months_map[mdy_text_match.group(1).lower()],
                int(mdy_text_match.group(2)),
            )
        elif dmy_num_match:
            p1, p2, yr = int(dmy_num_match.group(1)), int(dmy_num_match.group(2)), norm_year(dmy_num_match.group(3))
            day_val = p1 if p1 > 12 else (p2 if p2 > 12 else p1)
            mon_val = p2 if p1 > 12 else (p1 if p2 > 12 else p2)
            extracted_dt = date(yr, mon_val, day_val)
        elif my_text_match:
            extracted_dt = date(int(my_text_match.group(2)), months_map[my_text_match.group(1).lower()], 15)
            is_month_only = True
    except ValueError:
        return None

    if not extracted_dt:
        return None

    try:
        planned_dt = date.fromisoformat(planned_end_date_str)
    except Exception:
        planned_dt = date.today()

    formatted_date = (
        extracted_dt.strftime("%B %Y") if is_month_only else extracted_dt.strftime("%d %b %Y")
    )

    if is_month_only:
        month_diff = (extracted_dt.year * 12 + extracted_dt.month) - (planned_dt.year * 12 + planned_dt.month)
        if month_diff < 0:
            return {"formattedDate": formatted_date, "timeliness": "In Advance", "varianceLabel": f"{abs(month_diff)} month(s) early"}
        if month_diff == 0:
            return {"formattedDate": formatted_date, "timeliness": "On Time", "varianceLabel": "Within target month (On Time)"}
        return {"formattedDate": formatted_date, "timeliness": "Delayed", "varianceLabel": f"+{month_diff} month(s) delayed"}

    diff_days = (extracted_dt - planned_dt).days
    if diff_days < 0:
        return {"formattedDate": formatted_date, "timeliness": "In Advance", "varianceLabel": f"{abs(diff_days)} day(s) early"}
    if diff_days == 0:
        return {"formattedDate": formatted_date, "timeliness": "On Time", "varianceLabel": "Exact target date (0d variance)"}
    return {"formattedDate": formatted_date, "timeliness": "Delayed", "varianceLabel": f"+{diff_days} day(s) late"}


def _extract_from_bytes_and_name(name: str, raw_bytes: bytes) -> str:
    """Universal extractor supporting multi-page PDF, DOCX, XLSX/XLS, CSV, TXT, Images (OCR), and ZIP."""
    lower_name = (name or "").lower()

    if lower_name.endswith(".pdf") and PdfReader is not None:
        try:
            reader = PdfReader(io.BytesIO(raw_bytes))
            page_chunks = []
            for idx, page in enumerate(reader.pages):
                p_txt = page.extract_text() or ""
                page_chunks.append(f"=== PAGE {idx + 1} ===\n{p_txt}")
            return "\n\n".join(page_chunks)
        except Exception:
            return f"PDF File: {name}"

    if lower_name.endswith(".docx") and docx is not None:
        try:
            doc_obj = docx.Document(io.BytesIO(raw_bytes))
            parts = [p.text for p in doc_obj.paragraphs if p.text.strip()]
            for tbl in doc_obj.tables:
                for row in tbl.rows:
                    parts.append(" | ".join(cell.text.strip() for cell in row.cells if cell.text.strip()))
            return "\n".join(parts)
        except Exception:
            return f"DOCX File: {name}"

    if lower_name.endswith((".xlsx", ".xls")):
        try:
            excel_sheets = pd.read_excel(io.BytesIO(raw_bytes), sheet_name=None, dtype=str)
            sheet_blocks = []
            for s_idx, (sheet_name, df_sheet) in enumerate(excel_sheets.items()):
                df_clean = df_sheet.fillna("")
                rows_txt = [f"Sheet: {sheet_name}"]
                for _, r in df_clean.iterrows():
                    vals = [str(v).strip() for v in r.tolist() if str(v).strip() and str(v).strip().lower() != "nan"]
                    if vals:
                        rows_txt.append(" | ".join(vals))
                sheet_blocks.append(f"=== PAGE {s_idx + 1} ===\n" + "\n".join(rows_txt))
            return "\n\n".join(sheet_blocks)
        except Exception:
            return f"Excel File: {name}"

    if lower_name.endswith(".csv"):
        try:
            df_csv = pd.read_csv(io.BytesIO(raw_bytes), dtype=str).fillna("")
            rows_txt = []
            for _, r in df_csv.iterrows():
                vals = [str(v).strip() for v in r.tolist() if str(v).strip()]
                if vals:
                    rows_txt.append(" | ".join(vals))
            return "\n".join(rows_txt)
        except Exception:
            return raw_bytes.decode("utf-8", errors="ignore")

    if lower_name.endswith((".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tif", ".tiff")):
        if Image is not None and pytesseract is not None:
            try:
                img = Image.open(io.BytesIO(raw_bytes))
                frames = list(ImageSequence.Iterator(img)) if ImageSequence is not None else [img]
                ocr_pages = []
                for idx, frame in enumerate(frames):
                    ocr_txt = pytesseract.image_to_string(frame.convert("RGB")) or ""
                    ocr_pages.append(f"=== PAGE {idx + 1} ===\n{ocr_txt}")
                combined_ocr = "\n\n".join(ocr_pages).strip()
                if combined_ocr:
                    return combined_ocr
            except Exception:
                pass
        return f"Image Calendar File: {name}"

    if lower_name.endswith(".zip"):
        try:
            zip_blocks = []
            with zipfile.ZipFile(io.BytesIO(raw_bytes), "r") as zf:
                for z_idx, z_info in enumerate(zf.infolist()):
                    if z_info.is_dir() or z_info.filename.startswith("__MACOSX"):
                        continue
                    inner_bytes = zf.read(z_info.filename)
                    inner_text = _extract_from_bytes_and_name(z_info.filename, inner_bytes)
                    zip_blocks.append(f"=== PAGE {z_idx + 1} ({z_info.filename}) ===\n{inner_text}")
            return "\n\n".join(zip_blocks)
        except Exception:
            return f"ZIP Archive: {name}"

    try:
        decoded = raw_bytes.decode("utf-8", errors="ignore")
        cleaned = re.sub(r"[^\x09\x0A\x0D\x20-\x7E]", " ", decoded)
        cleaned = re.sub(r" {3,}", "\n", cleaned)
        return cleaned.strip() or f"File: {name}"
    except Exception:
        return f"File: {name}"


def extract_text_from_uploaded_file(uploaded_file) -> str:
    if uploaded_file is None:
        return ""
    raw_bytes = uploaded_file.read()
    uploaded_file.seek(0)
    return _extract_from_bytes_and_name(uploaded_file.name, raw_bytes)


def extract_programs_from_text(text_input: str) -> list:
    text = text_input or ""
    program_patterns = [
        (r"\bM\.?\s*B\.?\s*A\.?\b|\bMaster of Business Administration\b", "MBA"),
        (r"\bM\.?\s*C\.?\s*A\.?\b|\bMaster of Computer Applications\b", "MCA"),
        (r"\bB\.?\s*B\.?\s*A\.?\b|\bBachelor of Business Administration\b", "BBA"),
        (r"\bB\.?\s*C\.?\s*A\.?\b|\bBachelor of Computer Applications\b", "BCA"),
        (r"\bM\.?\s*Com\.?\b|\bMaster of Commerce\b", "M.Com"),
        (r"\bB\.?\s*Com\.?\b|\bBachelor of Commerce\b", "B.Com"),
        (r"\bM\.?\s*A\.?\s*(?:\(?JMC\)?|Journalism(?:\s*(?:&|and)\s*Mass\s*Comm(?:unication)?)?)\b", "MA JMC"),
        (r"\bM\.?\s*A\.?\s*(?:Mass\s*Comm(?:unication)?)\b", "MA Mass Comm"),
        (r"\bM\.?\s*A\.?\s*(?:English)\b", "MA English"),
        (r"\bM\.?\s*A\.?\s*(?:Economics)\b", "MA Economics"),
        (r"\bM\.?\s*A\.?\s*(?:Sociology)\b", "MA Sociology"),
        (r"\bM\.?\s*A\.?\s*(?:Political\s*Science)\b", "MA Political Science"),
        (r"\bB\.?\s*A\.?\s*(?:English)\b", "BA English"),
        (r"\bB\.?\s*A\.?\s*(?:Economics)\b", "BA Economics"),
        (r"\bM\.?\s*Sc\.?\s*(?:Mathematics|Maths)\b", "M.Sc Mathematics"),
        (r"\bM\.?\s*Sc\.?\s*(?:Geography)\b", "M.Sc Geography"),
        (r"\bB\.?\s*Sc\.?\b|\bBachelor of Science\b", "B.Sc"),
        (r"\bB\.?\s*A\.?\b|\bBachelor of Arts\b", "BA"),
        (r"\bP\.?\s*G\.?\s*D\.?\s*M\.?\b", "PGDM"),
        (r"\bExecutive\s+MBA\b", "Executive MBA"),
    ]
    found = []
    for pattern, canonical_name in program_patterns:
        if re.search(pattern, text, re.IGNORECASE):
            if canonical_name == "BA" and any(p in found for p in ["BA English", "BA Economics"]):
                continue
            if canonical_name not in found:
                found.append(canonical_name)
    return found


def resolve_fuzzy_circular_date(raw_phrase: str, intake_batch: str, fallback_iso: str) -> str:
    """
    v4.0 Fuzzy & Ordinal Date Resolver:
    Converts circular phrases ('Oct to Nov', '31st Dec', 'Last week of Dec', '1st week of Jan')
    into anchored ISO YYYY-MM-DD dates based on the intake year (e.g., July 2026 -> Jul-Dec 2026, Jan-Jun 2027).
    """
    txt = (raw_phrase or "").strip()
    if not txt:
        return fallback_iso

    iso_m = re.search(r"(\d{4})-(\d{2})-(\d{2})", txt)
    if iso_m:
        return iso_m.group(0)

    yr_m = re.search(r"(202\d)", intake_batch or "")
    base_yr = int(yr_m.group(1)) if yr_m else 2026
    is_july_intake = not (intake_batch or "").strip().lower().startswith("jan")

    months_map = {
        "jan": 1, "january": 1, "feb": 2, "february": 2, "mar": 3, "march": 3,
        "apr": 4, "april": 4, "may": 5, "jun": 6, "june": 6,
        "jul": 7, "july": 7, "aug": 8, "august": 8, "sep": 9, "sept": 9, "september": 9,
        "oct": 10, "october": 10, "nov": 11, "november": 11, "dec": 12, "december": 12,
    }
    last_day_map = {1: 31, 2: 28, 3: 31, 4: 30, 5: 31, 6: 30, 7: 31, 8: 31, 9: 30, 10: 31, 11: 30, 12: 31}

    def infer_year(m_num: int, explicit_yr: str = None) -> int:
        if explicit_yr:
            y_int = int(explicit_yr)
            return 2000 + y_int if y_int < 100 else y_int
        if is_july_intake:
            return base_yr if m_num >= 7 else base_yr + 1
        return base_yr

    # 1. Ordinal + Month (+ optional Year), e.g., "31st Dec", "15th Oct 2026"
    ord_m = re.search(
        r"(\d{1,2})(?:st|nd|rd|th)?\s+(Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|Jun(?:e)?|Jul(?:y)?|Aug(?:ust)?|Sep(?:t|tember)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)(?:\s+(202\d))?",
        txt,
        re.IGNORECASE,
    )
    if ord_m:
        d_val = min(int(ord_m.group(1)), 28 if ord_m.group(2).lower().startswith("feb") else 31)
        m_val = months_map[ord_m.group(2).lower()]
        y_val = infer_year(m_val, ord_m.group(3))
        try:
            return date(y_val, m_val, d_val).isoformat()
        except ValueError:
            pass

    # 2. Relative week phrases, e.g., "Last week of Dec", "1st week of Jan"
    wk_m = re.search(
        r"(1st|first|2nd|second|3rd|third|4th|fourth|last)\s+week\s+of\s+(Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|Jun(?:e)?|Jul(?:y)?|Aug(?:ust)?|Sep(?:t|tember)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)(?:\s+(202\d))?",
        txt,
        re.IGNORECASE,
    )
    if wk_m:
        wk_tok = wk_m.group(1).lower()
        m_val = months_map[wk_m.group(2).lower()]
        y_val = infer_year(m_val, wk_m.group(3))
        day_lookup = {"1st": 7, "first": 7, "2nd": 14, "second": 14, "3rd": 21, "third": 21, "4th": 28, "fourth": 28, "last": 28}
        return date(y_val, m_val, day_lookup.get(wk_tok, 28)).isoformat()

    # 3. Month ranges ("Oct to Nov", "Jan-Feb") -> anchor to end of the target end month
    rng_m = re.search(
        r"(Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|Jun(?:e)?|Jul(?:y)?|Aug(?:ust)?|Sep(?:t|tember)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)\s*(?:to|-|–)\s*(Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|Jun(?:e)?|Jul(?:y)?|Aug(?:ust)?|Sep(?:t|tember)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)(?:\s+(202\d))?",
        txt,
        re.IGNORECASE,
    )
    if rng_m:
        end_m_val = months_map[rng_m.group(2).lower()]
        y_val = infer_year(end_m_val, rng_m.group(3))
        return date(y_val, end_m_val, last_day_map[end_m_val]).isoformat()

    # 4. Single Month name ("November 2026" or "Dec")
    mon_m = re.search(
        r"\b(Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|Jun(?:e)?|Jul(?:y)?|Aug(?:ust)?|Sep(?:t|tember)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)\b(?:\s+(202\d))?",
        txt,
        re.IGNORECASE,
    )
    if mon_m:
        m_val = months_map[mon_m.group(1).lower()]
        y_val = infer_year(m_val, mon_m.group(2))
        return date(y_val, m_val, last_day_map[m_val]).isoformat()

    return fallback_iso


def run_calendar_extraction(text_input: str, meta: dict, source_label: str) -> list:
    """Parses calendar lines into structured milestones across multi-page, multi-semester files."""
    lower = f"{text_input} {source_label}".lower()
    detected_uni = meta.get("university", "").strip()
    if not detected_uni:
        if "jain" in lower:
            detected_uni = "Jain (Deemed-to-be University), Bengaluru"
        elif "venkateswara" in lower or "svu" in lower or "tirupati" in lower:
            detected_uni = "Sri Venkateswara University (CDOE), Tirupati"
        elif "kurukshetra" in lower or "kuk" in lower:
            detected_uni = "Kurukshetra University (CDOE)"
        elif "tamil nadu" in lower or "cutn" in lower:
            detected_uni = "Central University of Tamil Nadu (CDOE)"
        elif "vistas" in lower or "vels" in lower:
            detected_uni = "VISTAS (Vels Institute of Science, Technology & Advanced Studies)"
        elif "manipal university jaipur" in lower or "muj" in lower:
            detected_uni = "Manipal University Jaipur"
        elif "sikkim manipal" in lower or "smu" in lower:
            detected_uni = "Sikkim Manipal University"
        elif "vivekananda" in lower or "vgu" in lower:
            detected_uni = "Vivekananda Global University"
        elif "patil" in lower or "dypu" in lower:
            detected_uni = "D.Y. Patil Deemed to be University, Navi Mumbai"
        else:
            uni_title_match = re.search(r"([A-Z][A-Za-z&.,\s()-]{3,55}University[A-Za-z.,\s()-]{0,25})", text_input or "")
            detected_uni = uni_title_match.group(1).strip() if uni_title_match else "Unassigned University (Select from Dropdown)"

    detected_programs = extract_programs_from_text(f"{text_input}\n{source_label}")
    manual_prog = meta.get("program", "").strip()
    if detected_programs:
        if manual_prog and manual_prog not in detected_programs and not meta.get("auto_detect_program", True):
            target_programs = [manual_prog]
        else:
            target_programs = detected_programs
    else:
        target_programs = [manual_prog or "MBA"]

    primary_prog = target_programs[0]
    multi_prog_note = f" | Detected Programs: {', '.join(target_programs)}" if len(target_programs) > 1 else ""

    default_batch = meta.get("admissionBatch", "July 2026") or "July 2026"
    default_session = meta.get("academicSession", "July 2026 – June 2027") or "July 2026 – June 2027"
    default_sem = meta.get("semester", "Sem 1") or "Sem 1"
    auto_segregate_batches = meta.get("auto_segregate_batches", True)
    auto_detect_sem = meta.get("auto_detect_semester", True)

    roman_sem_map = {
        "i": "Sem 1", "l": "Sem 1", "1": "Sem 1", "1st": "Sem 1", "first": "Sem 1",
        "ii": "Sem 2", "ll": "Sem 2", "2": "Sem 2", "2nd": "Sem 2", "second": "Sem 2",
        "iii": "Sem 3", "lll": "Sem 3", "3": "Sem 3", "3rd": "Sem 3", "third": "Sem 3",
        "iv": "Sem 4", "4": "Sem 4", "4th": "Sem 4", "fourth": "Sem 4",
        "v": "Sem 5", "5": "Sem 5", "5th": "Sem 5", "fifth": "Sem 5",
        "vi": "Sem 6", "6": "Sem 6", "6th": "Sem 6", "sixth": "Sem 6",
    }

    def compute_session_for_batch_and_sem(batch_label: str, sem_label: str) -> str:
        m_b = re.match(r"^(Jan|July)\s+(202\d)$", batch_label.strip(), re.IGNORECASE)
        if not m_b:
            return default_session
        mon = m_b.group(1).capitalize()
        base_yr = int(m_b.group(2))
        m_s = re.search(r"(\d+)", sem_label or "Sem 1")
        sem_num = int(m_s.group(1)) if m_s else 1
        year_offset = (sem_num - 1) // 2
        eff_yr = base_yr + year_offset
        return f"Jan {eff_yr} – June {eff_yr}" if mon == "Jan" else f"July {eff_yr} – June {eff_yr + 1}"

    def detect_line_semester(txt: str, current_sem: str) -> str:
        if not auto_detect_sem:
            return current_sem
        m_sem = re.search(
            r"\b(?:SEMESTER|SEM)\s*[-–:]?\s*(VI|IV|V|III|LLL|II|LL|I|L|[1-6])(?:\b|[-–\s(])",
            txt,
            re.IGNORECASE,
        )
        if m_sem:
            token = m_sem.group(1).lower()
            if token in roman_sem_map:
                return roman_sem_map[token]
        return current_sem

    def detect_line_batch_and_session(txt: str, current_batch: str, current_sem: str):
        if not auto_segregate_batches:
            return current_batch, compute_session_for_batch_and_sem(current_batch, current_sem)
        m_batch = re.search(r"\b(Jan(?:uary)?|Jul(?:y)?)\s*[-/]?\s*(202\d)\b", txt, re.IGNORECASE)
        if m_batch:
            mon_raw = m_batch.group(1).lower()
            yr = int(m_batch.group(2))
            norm_mon = "Jan" if mon_raw.startswith("jan") else "July"
            b_label = f"{norm_mon} {yr}"
            return b_label, compute_session_for_batch_and_sem(b_label, current_sem)
        return current_batch, compute_session_for_batch_and_sem(current_batch, current_sem)

    rules = [
        {"keywords": ["orientation", "induction", "commencement of semester", "commencement of first", "commencement of second", "start session", "lms access"], "department": "LMS Operations", "category": "Orientation & Onboarding", "defaultStart": "2026-10-17", "defaultEnd": "2026-10-20"},
        {"keywords": ["live", "pcp", "academic classes", "discussion forum", "webinar"], "department": "Online Session Dept", "category": "Live Online Sessions / PCP", "defaultStart": "2026-10-23", "defaultEnd": "2027-01-31"},
        {"keywords": ["assignment", "cia", "internal", "continuous assessment"], "department": "LMS Operations", "category": "Internal Marks / CIA / Assignments", "defaultStart": "2026-12-15", "defaultEnd": "2027-02-14"},
        {"keywords": ["mock", "preparatory", "notification", "hall ticket"], "department": "Exam Department", "category": "Mock Tests & Exam Prep", "defaultStart": "2027-02-17", "defaultEnd": "2027-02-27"},
        {"keywords": ["term end", "end online exam", "semester end", "online examination"], "department": "Exam Department", "category": "Term-End Examinations", "defaultStart": "2027-03-03", "defaultEnd": "2027-03-18"},
        {"keywords": ["result", "declaration", "fee payment", "next semester"], "department": "Exam Department", "category": "Results & Progression", "defaultStart": "2027-04-20", "defaultEnd": "2027-04-25"},
    ]

    date_token_regex = re.compile(
        r"(\d{1,2}(?:st|nd|rd|th)?\s+[A-Za-z]+(?:\s+\d{4})?(?:\s*[-–to]+\s*\d{1,2}(?:st|nd|rd|th)?\s+[A-Za-z]+(?:\s+\d{4})?)?|(?:1st|first|2nd|second|3rd|third|4th|fourth|last)\s+week\s+of\s+[A-Za-z]+(?:\s+\d{4})?|[A-Za-z]+(?:\s+\d{4})?\s*(?:to|-|–)\s*[A-Za-z]+(?:\s+\d{4})?|Before\s+\d{1,2}(?:st|nd|rd|th)?\s+[A-Za-z]+(?:\s+\d{4})?)",
        re.IGNORECASE,
    )

    raw_pages = re.split(r"===\s*PAGE\s+\d+\s*===", text_input or "")
    pages_to_process = [p.strip() for p in raw_pages if p.strip()] or [text_input or ""]

    parsed = []
    ts = int(datetime.now().timestamp())
    active_batch_ctx = default_batch
    active_sem_ctx = default_sem

    for p_idx, page_body in enumerate(pages_to_process):
        header_lines = page_body.splitlines()[:14]
        for h_line in header_lines:
            if "semester" in h_line.lower() or re.search(r"\bsem\s*[-–:]?\s*(vi|iv|v|iii|lll|ii|ll|i|l|[1-6])\b", h_line, re.IGNORECASE):
                if "commencement of" not in h_line.lower() or "tentative" not in h_line.lower():
                    active_sem_ctx = detect_line_semester(h_line, active_sem_ctx)
            if any(tag in h_line.lower() for tag in ["batch", "intake", "admission", "cycle", "session"]):
                active_batch_ctx, _ = detect_line_batch_and_session(h_line, active_batch_ctx, active_sem_ctx)

        page_lines = [l.strip() for l in page_body.splitlines() if len(l.strip()) > 3]
        page_dates_pool = []
        for pl in page_lines:
            for dm in date_token_regex.findall(pl):
                if dm.strip() not in page_dates_pool:
                    page_dates_pool.append(dm.strip())

        page_parsed_start_idx = len(parsed)
        date_cursor = 0

        for l_idx, line in enumerate(page_lines):
            l_lower = line.lower()
            if "semester" in l_lower or re.search(r"\bsem\s*[-–:]?\s*(vi|iv|v|iii|lll|ii|ll|i|l|[1-6])\b", l_lower):
                if "commencement of" not in l_lower or "tentative" not in l_lower:
                    active_sem_ctx = detect_line_semester(line, active_sem_ctx)
            if any(tag in l_lower for tag in ["batch", "intake", "admission", "cycle", "session", "semester", "sem"]):
                active_batch_ctx, _ = detect_line_batch_and_session(line, active_batch_ctx, active_sem_ctx)

            sub_segments = re.split(
                r"(?=\b(?:Commencement of|Orientation and induction|Opening of Assignments|Live session academic|Last date of Internal|Term End Examination|Exam Preparatory Break|Mock Test|Term End Semester|Result Declaration|Last Date of Fee Payment)\b)",
                line,
                flags=re.IGNORECASE,
            )
            sub_segments = [s.strip() for s in sub_segments if len(s.strip()) > 4]

            for s_idx, seg in enumerate(sub_segments):
                s_lower = seg.lower()
                matched_rule = next((r for r in rules if any(kw in s_lower for kw in r["keywords"])), None)
                if matched_rule:
                    row_sem = active_sem_ctx
                    row_batch, row_session = detect_line_batch_and_session(seg, active_batch_ctx, row_sem)

                    inline_dates = date_token_regex.findall(seg)
                    if not inline_dates and l_idx + 1 < len(page_lines):
                        next_line_dates = date_token_regex.findall(page_lines[l_idx + 1])
                        if next_line_dates and not any(kw in page_lines[l_idx + 1].lower() for r in rules for kw in r["keywords"]):
                            inline_dates = next_line_dates

                    if inline_dates:
                        extracted_date_str = " – ".join(inline_dates[:2])
                    elif date_cursor < len(page_dates_pool):
                        extracted_date_str = page_dates_pool[date_cursor]
                        date_cursor += 1
                    else:
                        extracted_date_str = "Extracted from Schedule"

                    clean_title = date_token_regex.sub("", seg)
                    clean_title = re.sub(r"\b(?:Dates\s*-?\s*From|Dates\s*-?\s*To)\b", "", clean_title, flags=re.IGNORECASE)
                    clean_title = re.sub(r"[|:\t]+", " ", clean_title).strip()
                    if len(clean_title) < 5:
                        continue

                    resolved_end_iso = resolve_fuzzy_circular_date(
                        extracted_date_str, row_batch, matched_rule["defaultEnd"]
                    )
                    parsed.append(
                        {
                            "id": f"ext-{ts}-p{p_idx}-{l_idx}-{s_idx}",
                            "university": detected_uni,
                            "admissionBatch": row_batch,
                            "academicSession": row_session,
                            "program": primary_prog,
                            "detectedPrograms": target_programs,
                            "specialization": meta.get("specialization", "General"),
                            "semester": row_sem,
                            "department": matched_rule["department"],
                            "category": matched_rule["category"],
                            "title": clean_title[:140],
                            "startDate": matched_rule["defaultStart"],
                            "endDate": resolved_end_iso,
                            "displayDate": extracted_date_str,
                            "status": "Planned",
                            "owner": f"{matched_rule['department']} Manager",
                            "notes": f"Auto-extracted via {source_label} (Page {p_idx + 1}){multi_prog_note}",
                            "deptPlans": [],
                            "closureProof": None,
                        }
                    )

        if len(parsed) == page_parsed_start_idx and len(pages_to_process) > 1:
            row_session = compute_session_for_batch_and_sem(active_batch_ctx, active_sem_ctx)
            parsed.append(
                {
                    "id": f"ext-{ts}-p{p_idx}-summary",
                    "university": detected_uni,
                    "admissionBatch": active_batch_ctx,
                    "academicSession": row_session,
                    "program": primary_prog,
                    "detectedPrograms": target_programs,
                    "specialization": meta.get("specialization", "General"),
                    "semester": active_sem_ctx,
                    "department": "Exam Department",
                    "category": "Term-End Examinations",
                    "title": f"{active_sem_ctx} Academic Schedule (PCP, LMS Assignments & Term-End Exams)",
                    "startDate": "2027-03-21",
                    "endDate": "2027-09-03",
                    "displayDate": " – ".join(page_dates_pool[:2]) if page_dates_pool else "Extracted from Page",
                    "status": "Planned",
                    "owner": "Exam Manager",
                    "notes": f"Auto-extracted via {source_label} (Page {p_idx + 1}){multi_prog_note}",
                    "deptPlans": [],
                    "closureProof": None,
                }
            )

    if not parsed:
        base_fields = {
            "university": detected_uni,
            "admissionBatch": meta.get("admissionBatch", "July 2026"),
            "academicSession": meta.get("academicSession", "July 2026 – June 2027"),
            "program": primary_prog,
            "detectedPrograms": target_programs,
            "specialization": meta.get("specialization", "General"),
            "semester": meta.get("semester", "Sem 1"),
            "deptPlans": [],
            "closureProof": None,
        }
        parsed = [
            {**base_fields, "id": f"ext-{ts}-1", "department": "LMS Operations", "category": "Orientation & Onboarding", "title": "Batch Induction & LMS Self-Learning Portal Activation", "startDate": "2026-08-01", "endDate": "2026-08-10", "displayDate": "01 Aug 2026 – 10 Aug 2026", "status": "Planned", "owner": "LMS Manager", "notes": f"Extracted from {source_label}{multi_prog_note}"},
            {**base_fields, "id": f"ext-{ts}-2", "department": "Online Session Dept", "category": "Live Online Sessions / PCP", "title": "Live Online Academic Sessions & Discussion Forums", "startDate": "2026-08-15", "endDate": "2026-11-20", "displayDate": "15 Aug 2026 – 20 Nov 2026", "status": "Planned", "owner": "Online Session Manager", "notes": f"Extracted from {source_label}{multi_prog_note}"},
            {**base_fields, "id": f"ext-{ts}-3", "department": "Exam Department", "category": "Internal Marks / CIA / Assignments", "title": "Continuous Internal Evaluation (CIA) Marks Submission", "startDate": "2026-11-01", "endDate": "2026-11-25", "displayDate": "Before 25 Nov 2026", "status": "Action Required", "owner": "Exam Manager", "notes": f"Extracted from {source_label}{multi_prog_note}"},
            {**base_fields, "id": f"ext-{ts}-4", "department": "Exam Department", "category": "Term-End Examinations", "title": "Semester Term-End Online Examinations & Result Declaration", "startDate": "2026-12-05", "endDate": "2026-12-22", "displayDate": "05 Dec 2026 – 22 Dec 2026", "status": "Planned", "owner": "Exam Manager", "notes": f"Extracted from {source_label}{multi_prog_note}"},
        ]
    return parsed


# ============================================================================
# AUTH, SECRETS, EMAIL DISPATCH, ALLIANCE PARTNERS & PROVISIONAL YTBP HELPERS
# ============================================================================
def get_initial_users():
    secret_users = []
    seen_emails = set()
    try:
        raw_secret_users = st.secrets.get("authorized_users", None)
        if raw_secret_users:
            for idx, item in enumerate(raw_secret_users):
                email_val = str(item.get("email", "")).strip().lower()
                if not email_val or email_val in seen_emails:
                    continue
                seen_emails.add(email_val)
                role_val = str(item.get("role", "AUDITOR")).strip().upper()
                if role_val not in ROLE_PERMISSIONS:
                    role_val = "AUDITOR"
                unis_raw = item.get("allowed_universities", ["ALL"])
                unis_list = [u.strip() for u in unis_raw.split(",") if u.strip()] if isinstance(unis_raw, str) else (list(unis_raw) if unis_raw else ["ALL"])
                secret_users.append(
                    {
                        "id": f"sec-usr-{idx + 1}",
                        "name": str(item.get("name", email_val.split("@")[0].title())),
                        "email": email_val,
                        "mobile": str(item.get("mobile", "")).strip(),
                        "role": role_val,
                        "allowed_universities": unis_list or ["ALL"],
                        "sso_enabled": bool(item.get("sso_enabled", True)),
                        "active": bool(item.get("active", True)),
                        "source": "Streamlit Secrets",
                    }
                )
    except Exception:
        secret_users = []

    if secret_users:
        return secret_users

    return [
        {"id": "usr-1", "name": "Dr. Sandeep Shrivastava", "email": "sandeep.shrivastava@university-ops.edu.in", "mobile": "+919820010001", "role": "ADMIN_PORTAL_MANAGER", "allowed_universities": ["ALL"], "sso_enabled": True, "active": True, "source": "Executive Directory"},
        {"id": "usr-2", "name": "Sneha Deshmukh", "email": "lms.manager@university-ops.edu.in", "mobile": "+919820010002", "role": "LMS_MANAGER", "allowed_universities": ["ALL"], "sso_enabled": True, "active": True, "source": "Default Directory"},
        {"id": "usr-3", "name": "Anand Kulkarni", "email": "session.manager@university-ops.edu.in", "mobile": "+919820010003", "role": "SESSION_MANAGER", "allowed_universities": ["ALL"], "sso_enabled": True, "active": True, "source": "Default Directory"},
        {"id": "usr-4", "name": "Prof. Meera Nair", "email": "exam.manager@university-ops.edu.in", "mobile": "+919820010004", "role": "EXAM_MANAGER", "allowed_universities": ["ALL"], "sso_enabled": True, "active": True, "source": "Default Directory"},
        {"id": "usr-5", "name": "Vikramjit Rao", "email": "auditor@university-ops.edu.in", "mobile": "+919820010005", "role": "AUDITOR", "allowed_universities": ["ALL"], "sso_enabled": True, "active": True, "source": "Default Directory"},
    ]


def find_authorized_user(identifier: str):
    ident = (identifier or "").strip().lower()
    if not ident:
        return None
    norm_digits = re.sub(r"\D", "", ident)
    for u in st.session_state.authorized_users:
        if not u.get("active", True):
            continue
        if u["email"].strip().lower() == ident:
            return u
        u_digits = re.sub(r"\D", "", u.get("mobile", ""))
        if norm_digits and u_digits and (u_digits == norm_digits or u_digits.endswith(norm_digits[-10:])):
            return u
    return None


def fetch_public_google_sheet_or_doc(url: str):
    clean_url = (url or "").strip()
    if not clean_url:
        return False, ""
    try:
        sheet_match = re.search(r"docs\.google\.com/spreadsheets/d/([a-zA-Z0-9_-]+)", clean_url)
        doc_match = re.search(r"docs\.google\.com/document/d/([a-zA-Z0-9_-]+)", clean_url)
        file_match = re.search(r"drive\.google\.com/file/d/([a-zA-Z0-9_-]+)", clean_url)
        export_url = None
        if sheet_match:
            export_url = f"https://docs.google.com/spreadsheets/d/{sheet_match.group(1)}/export?format=csv"
        elif doc_match:
            export_url = f"https://docs.google.com/document/d/{doc_match.group(1)}/export?format=txt"
        elif file_match:
            export_url = f"https://drive.google.com/uc?export=download&id={file_match.group(1)}"

        if export_url:
            resp = requests.get(export_url, timeout=8)
            if resp.status_code == 200 and "<html" not in resp.text[:300].lower():
                return True, resp.text[:15000]
    except Exception:
        pass
    return False, ""


def get_smtp_configuration():
    try:
        if not hasattr(st, "secrets"):
            return None
        cfg = st.secrets.get("smtp", None)
        if cfg is None:
            host_val = st.secrets.get("SMTP_HOST") or st.secrets.get("smtp_host")
            user_val = st.secrets.get("SMTP_USER") or st.secrets.get("smtp_username") or st.secrets.get("smtp_user")
            pass_val = st.secrets.get("SMTP_PASS") or st.secrets.get("smtp_password") or st.secrets.get("smtp_pass")
            port_val = st.secrets.get("SMTP_PORT") or st.secrets.get("smtp_port") or 587
            from_val = st.secrets.get("SMTP_FROM") or st.secrets.get("smtp_from_email") or user_val
            if host_val or user_val or pass_val:
                cfg = {"host": host_val, "port": port_val, "username": user_val, "password": pass_val, "from_email": from_val}
        if not cfg:
            return None
        host = str(cfg.get("host", "")).strip()
        username = str(cfg.get("username", "")).strip()
        password = str(cfg.get("password", "")).replace(" ", "").strip()
        port = int(cfg.get("port", 587))
        from_email = str(cfg.get("from_email", username)).strip() or username
        if host and username and password:
            return {"host": host, "port": port, "username": username, "password": password, "from_email": from_email}
    except Exception:
        return None
    return None


def dispatch_otp_code(user_record: dict, otp_code: str):
    smtp_cfg = get_smtp_configuration()
    if not smtp_cfg:
        return False, "SMTP not configured yet — add `[smtp]` in Streamlit Cloud Settings → Secrets to send real emails."
    try:
        role_title = ROLE_PERMISSIONS[user_record["role"]]["label"]
        msg = EmailMessage()
        msg["Subject"] = f"{otp_code} is your Academic Operations Portal Verification Code"
        msg["From"] = f"Academic Operations Portal <{smtp_cfg['from_email']}>"
        msg["To"] = user_record["email"]
        msg.set_content(f"Hello {user_record['name']},\n\nYour 6-digit OTP to access the Academic Operations Portal as {role_title} is: {otp_code}\nValid for 5 minutes.\n")
        if smtp_cfg["port"] == 465:
            with smtplib.SMTP_SSL(smtp_cfg["host"], 465, timeout=12) as server:
                server.login(smtp_cfg["username"], smtp_cfg["password"])
                server.send_message(msg)
        else:
            with smtplib.SMTP(smtp_cfg["host"], smtp_cfg["port"], timeout=12) as server:
                server.ehlo()
                server.starttls()
                server.ehlo()
                server.login(smtp_cfg["username"], smtp_cfg["password"])
                server.send_message(msg)
        return True, f"Live 6-digit OTP email sent to {user_record['email']} via {smtp_cfg['host']}"
    except Exception as exc:
        return False, f"SMTP Delivery Error: {exc}"


def get_dynamic_recipients_for_dept(department_name: str, extra_emails: list = None) -> list:
    rules = st.session_state.get("notification_rules", {})
    configured = list(rules.get(department_name, []))
    for u in st.session_state.authorized_users:
        if not u.get("active", True):
            continue
        r_perms = ROLE_PERMISSIONS.get(u["role"], {})
        if department_name in r_perms.get("allowed_departments", []) and u["role"] != "ADMIN_PORTAL_MANAGER":
            if u["email"] not in configured:
                configured.append(u["email"])
    if extra_emails:
        for em in extra_emails:
            if em and em.strip() and em.strip() not in configured:
                configured.append(em.strip())
    return configured


def get_dynamic_cc_for_dept(department_name: str) -> list:
    cc_rules = st.session_state.get("notification_cc_rules", {})
    return sorted(list({e.strip().lower() for e in cc_rules.get(department_name, []) if e and "@" in e}))


def get_dynamic_admin_recipients() -> list:
    rules = st.session_state.get("notification_rules", {})
    admins = list(rules.get("ADMIN_UPDATES", []))
    for u in st.session_state.authorized_users:
        if u.get("active", True) and u["role"] == "ADMIN_PORTAL_MANAGER":
            if u["email"] not in admins:
                admins.append(u["email"])
    return admins


def resolve_member_name_for_email(email_addr: str, fallback_dept: str = "Team Member") -> str:
    clean_em = (email_addr or "").strip().lower()
    for u in st.session_state.authorized_users:
        if u["email"].strip().lower() == clean_em:
            return u["name"]
    if "@" in clean_em:
        return clean_em.split("@")[0].replace(".", " ").replace("_", " ").title()
    return f"{fallback_dept} Lead"


def compute_suggested_internal_date(end_date_str: str) -> str:
    try:
        dt = date.fromisoformat((end_date_str or "").strip())
        return (dt - timedelta(days=5)).strftime("%d %b %Y")
    except Exception:
        return "5 Days Prior to Official Deadline"


def add_working_days(start_dt: date, working_days: int = 5) -> date:
    curr = start_dt
    added = 0
    while added < working_days:
        curr += timedelta(days=1)
        if curr.weekday() < 5:
            added += 1
    return curr


def get_alliance_partners_for_uni(university_name: str) -> list:
    ap_map = st.session_state.get("alliance_partners", {})
    uni_specific = [e.strip().lower() for e in ap_map.get(university_name, []) if e and "@" in e]
    if uni_specific:
        return sorted(list(set(uni_specific)))
    default_ap = [e.strip().lower() for e in ap_map.get("DEFAULT_ALLIANCE", []) if e and "@" in e]
    return sorted(list(set(default_ap)))


def send_alliance_partner_schedule_email(university_name: str, intake_batch: str, trigger_reason: str, admin_name: str):
    recipients = get_alliance_partners_for_uni(university_name)
    today_dt = date.today()
    next_rem_dt = add_working_days(today_dt, 5)
    tracker_key = f"{university_name}||{intake_batch}"
    existing_tracker = st.session_state.alliance_reminder_tracker.get(tracker_key, {})
    reminder_num = existing_tracker.get("reminderCount", 0) + 1

    st.session_state.alliance_reminder_tracker[tracker_key] = {
        "university": university_name,
        "intakeBatch": intake_batch,
        "allianceEmails": ", ".join(recipients) if recipients else "Not Assigned",
        "lastSentDate": today_dt.isoformat(),
        "nextReminderDate": next_rem_dt.isoformat(),
        "reminderCount": reminder_num,
        "status": "Awaiting Official Calendar Update",
    }

    subject = f"[Action Required | Follow-Up #{reminder_num}] Official Academic Calendar & Schedule Update – {university_name} ({intake_batch})"
    headline = f"University Alliance Schedule Coordination ({university_name})"
    body_intro = (
        f"Dear Alliance Partner,<br/><br/>"
        f"<strong>Trigger:</strong> {trigger_reason} (Initiated by <strong>{admin_name}</strong>).<br/>"
        f"Please coordinate with <strong>{university_name}</strong> (<strong>{intake_batch}</strong>) and upload the official Academic Calendar. "
        f"An automated reminder will trigger every <strong>5 working days</strong> until updated (Next Reminder: <strong>{next_rem_dt.strftime('%d %b %Y')}</strong>)."
    )
    placeholder_row = [
        {
            "university": university_name,
            "admissionBatch": intake_batch,
            "semester": "All Semesters",
            "title": "Official University Academic Calendar Submission & Schedule Verification",
            "displayDate": "Awaiting University Calendar",
            "managerDeadline": f"Follow-up #{reminder_num} (Next: {next_rem_dt.isoformat()})",
            "status": "YTBP / Pending Update",
        }
    ]
    return send_workflow_notification_email(
        recipients=recipients,
        subject=subject,
        headline=headline,
        body_intro=body_intro,
        task_rows=placeholder_row,
        cta_note="Upload the official calendar in Step 1 (Upload & Extract) to stop 5-working-day reminders.",
        cc_recipients=get_dynamic_cc_for_dept("ALLIANCE_PARTNER"),
    )


def generate_provisional_ytbp_schedule(university_name: str, intake_batch: str, program_name: str = "MBA") -> list:
    yr_match = re.search(r"(202\d)", intake_batch)
    yr = int(yr_match.group(1)) if yr_match else 2026
    is_jan = intake_batch.strip().lower().startswith("jan")
    anchor_start = date(yr, 1, 15) if is_jan else date(yr, 7, 15)
    session_lbl = f"Jan {yr} – June {yr}" if is_jan else f"July {yr} – June {yr + 1}"
    ts = int(datetime.now().timestamp())

    templates = [
        ("LMS Operations", "Orientation & Onboarding", "Provisional LMS Access & Orientation Readiness (YTBP)", 0, 7),
        ("Online Session Dept", "Live Online Sessions / PCP", "Provisional Bridge / Foundation Live Sessions (YTBP)", 10, 75),
        ("LMS Operations", "Internal Marks / CIA / Assignments", "Provisional CIA / Assignment Portal Readiness (YTBP)", 60, 95),
        ("Exam Department", "Term-End Examinations", "Provisional Term-End Exam & Hall Ticket Readiness (YTBP)", 110, 135),
    ]
    rows = []
    for idx, (dept, cat, title, off_s, off_e) in enumerate(templates):
        s_dt = anchor_start + timedelta(days=off_s)
        e_dt = anchor_start + timedelta(days=off_e)
        rows.append(
            {
                "id": f"ytbp-{ts}-{idx}",
                "university": university_name,
                "admissionBatch": intake_batch,
                "academicSession": session_lbl,
                "program": program_name,
                "detectedPrograms": [program_name],
                "specialization": "General",
                "semester": "Sem 1",
                "department": dept,
                "category": cat,
                "title": title,
                "startDate": s_dt.isoformat(),
                "endDate": e_dt.isoformat(),
                "displayDate": f"Provisional: {s_dt.strftime('%d %b %Y')} – {e_dt.strftime('%d %b %Y')} (YTBP)",
                "status": "YTBP",
                "owner": f"{dept} Manager",
                "notes": "Provisional baseline generated while awaiting official university calendar via Alliance Partner.",
                "deptPlans": [],
                "closureProof": None,
            }
        )
    return rows


def send_sla_commitment_email_to_members(
    recipients: list,
    department_name: str,
    university_name: str,
    admin_name: str,
    task_rows: list,
    cc_recipients: list = None,
):
    clean_recipients = sorted(list({r.strip().lower() for r in (recipients or []) if r and "@" in r}))
    clean_cc = sorted(list({c.strip().lower() for c in (cc_recipients or []) if c and "@" in c and c.strip().lower() not in clean_recipients}))
    batches_list = sorted(list({t.get("admissionBatch", "") for t in task_rows if t.get("admissionBatch")}))
    sessions_list = sorted(list({t.get("academicSession", "") for t in task_rows if t.get("academicSession")}))
    batch_str = ", ".join(batches_list) or "Current Intake"
    session_str = ", ".join(sessions_list) or "Current Academic Session"
    subject = f"Action Required: SLA Commitment for {department_name} Deliverables – {university_name} ({batch_str})"

    log_entry = {
        "timestamp": datetime.now().strftime("%Y-%m-%d %I:%M %p"),
        "recipients": ", ".join(clean_recipients) if clean_recipients else "No recipients configured",
        "cc": ", ".join(clean_cc) if clean_cc else "—",
        "subject": subject,
        "headline": f"SLA Commitment Notice ({department_name})",
        "taskCount": len(task_rows),
        "deliveryStatus": "Pending",
    }

    if not clean_recipients:
        log_entry["deliveryStatus"] = "Skipped (No Recipient Emails)"
        st.session_state.email_dispatch_logs.insert(0, log_entry)
        return False, "No valid recipient email IDs configured."

    smtp_cfg = get_smtp_configuration()
    if not smtp_cfg:
        log_entry["deliveryStatus"] = "Logged in Portal (SMTP Not Configured)"
        st.session_state.email_dispatch_logs.insert(0, log_entry)
        cc_note = f" (CC: {', '.join(clean_cc)})" if clean_cc else ""
        return False, f"SLA email logged for {', '.join(clean_recipients)}{cc_note} (configure SMTP in Secrets for live email)."

    plain_deliverables = []
    html_deliverables = []
    for t in task_rows:
        progs_str = ", ".join(t.get("detectedPrograms") or [t.get("program", "All Programs")])
        sem_str = t.get("semester", "Sem 1")
        uni_deadline = t.get("displayDate", t.get("endDate", ""))
        internal_target = compute_suggested_internal_date(t.get("endDate", ""))

        plain_deliverables.append(
            f"- Deliverable / Milestone: {t.get('title', '')}\n"
            f"- Program & Semester: {progs_str} – {sem_str}\n"
            f"- Official University Deadline: {uni_deadline}\n"
            f"- Target Internal Completion Date: {internal_target}"
        )
        html_deliverables.append(
            f"""
            <ul style="margin:0 0 14px 0;padding:12px 16px 12px 30px;background:#f8fafc;border:1px solid #e2e8f0;border-left:4px solid #4f46e5;border-radius:8px;color:#1e293b;font-size:13px;line-height:1.6;">
                <li><strong>Deliverable / Milestone:</strong> {t.get('title', '')}</li>
                <li><strong>Program &amp; Semester:</strong> {progs_str} – {sem_str}</li>
                <li><strong>Official University Deadline:</strong> {uni_deadline}</li>
                <li><strong>Target Internal Completion Date:</strong> <span style="color:#4338ca;font-weight:700;">{internal_target}</span></li>
            </ul>
            """
        )

    deliverables_plain_block = "\n\n".join(plain_deliverables)
    deliverables_html_block = "\n".join(html_deliverables)

    try:
        if smtp_cfg["port"] == 465:
            server = smtplib.SMTP_SSL(smtp_cfg["host"], 465, timeout=12)
        else:
            server = smtplib.SMTP(smtp_cfg["host"], smtp_cfg["port"], timeout=12)
            server.ehlo()
            server.starttls()
            server.ehlo()

        with server:
            server.login(smtp_cfg["username"], smtp_cfg["password"])
            for recip_email in clean_recipients:
                member_name = resolve_member_name_for_email(recip_email, department_name)
                plain_body = (
                    f"Dear {member_name},\n\n"
                    f"Please be advised that the official Academic Calendar for {university_name} ({batch_str} | {session_str}) "
                    f"has been verified and published on the University Academic Command Portal by {admin_name}.\n\n"
                    f"In alignment with the university schedule, the following deliverable(s) have been assigned to you under {department_name}:\n\n"
                    f"{deliverables_plain_block}\n\n"
                    f"Required Actions:\n"
                    f"1. Access the University Academic Operations Portal: https://university-academic-command-ad99.streamlit.app/\n"
                    f"2. Navigate to Step 4 (LMS → Session → Exam).\n"
                    f"3. Select your committed internal completion date for each assigned task and click \"Commit Deadline & Notify Admin\".\n"
                    f"4. Upon completion of the deliverable, select \"Mark Completed & Notify Admin\" to update the live SLA tracker.\n\n"
                    f"Governance Note: To maintain clear accountability and auditability, these tasks are role-locked to your department. "
                    f"Kindly submit your committed completion dates within 24 hours of receiving this notice.\n\n"
                    f"Best regards,\n"
                    f"Academic Operations & Governance Desk\n"
                    f"University Academic Operations Portal\n"
                )
                html_body = f"""
                <div style="font-family:'Segoe UI',Arial,sans-serif;max-width:650px;margin:auto;padding:26px;border:1px solid #e2e8f0;border-radius:14px;background:#ffffff;color:#1e293b;font-size:13.5px;line-height:1.6;">
                    <p style="margin:0 0 14px 0;">Dear <strong>{member_name}</strong>,</p>
                    <p style="margin:0 0 14px 0;">
                        Please be advised that the official Academic Calendar for <strong>{university_name}</strong>
                        (<strong>{batch_str}</strong> | <strong>{session_str}</strong>) has been verified and published on the
                        University Academic Operations Portal by <strong>{admin_name}</strong>.
                    </p>
                    <p style="margin:0 0 12px 0;">
                        In alignment with the university schedule, the following deliverable(s) have been assigned to you under <strong>{department_name}</strong>:
                    </p>
                    {deliverables_html_block}
                    <p style="margin:16px 0 8px 0;font-weight:700;color:#0f172a;">Required Actions:</p>
                    <ol style="margin:0 0 16px 0;padding-left:22px;color:#334155;">
                        <li>Access the University Academic Operations Portal: <a href="https://university-academic-command-ad99.streamlit.app/" style="color:#4338ca;font-weight:600;">https://university-academic-command-ad99.streamlit.app/</a></li>
                        <li>Navigate to <strong>Step 4 (LMS &rarr; Session &rarr; Exam)</strong>.</li>
                        <li>Select your committed internal completion date for each assigned task and click <strong>&ldquo;Commit Deadline &amp; Notify Admin&rdquo;</strong>.</li>
                        <li>Upon completion of the deliverable, select <strong>&ldquo;Mark Completed &amp; Notify Admin&rdquo;</strong> to update the live SLA tracker.</li>
                    </ol>
                    <div style="margin:16px 0;padding:12px 15px;background:#fffbeb;border:1px solid #fde68a;border-left:4px solid #f59e0b;border-radius:8px;font-size:12.5px;color:#78350f;">
                        <strong>Governance Note:</strong> To maintain clear accountability and auditability, these tasks are role-locked to your department. Kindly submit your committed completion dates within 24 hours of receiving this notice.
                    </div>
                    <p style="margin:18px 0 0 0;color:#475569;font-size:13px;">
                        Best regards,<br/>
                        <strong>Academic Operations &amp; Governance Desk</strong><br/>
                        University Academic Operations Portal
                    </p>
                </div>
                """
                msg = EmailMessage()
                msg["Subject"] = subject
                msg["From"] = f"Academic Operations & Governance Desk <{smtp_cfg['from_email']}>"
                msg["To"] = recip_email
                if clean_cc:
                    msg["Cc"] = ", ".join(clean_cc)
                msg.set_content(plain_body)
                msg.add_alternative(html_body, subtype="html")
                server.send_message(msg)

        log_entry["deliveryStatus"] = "✅ Sent Live via SMTP"
        st.session_state.email_dispatch_logs.insert(0, log_entry)
        cc_note = f" (CC: {', '.join(clean_cc)})" if clean_cc else ""
        return True, f"SLA commitment email sent to {', '.join(clean_recipients)}{cc_note}"
    except Exception as exc:
        log_entry["deliveryStatus"] = f"❌ SMTP Error: {exc}"
        st.session_state.email_dispatch_logs.insert(0, log_entry)
        return False, f"Email dispatch error: {exc}"


def send_workflow_notification_email(
    recipients: list,
    subject: str,
    headline: str,
    body_intro: str,
    task_rows: list,
    cta_note: str,
    cc_recipients: list = None,
):
    clean_recipients = sorted(list({r.strip().lower() for r in (recipients or []) if r and "@" in r}))
    clean_cc = sorted(list({c.strip().lower() for c in (cc_recipients or []) if c and "@" in c and c.strip().lower() not in clean_recipients}))
    log_entry = {
        "timestamp": datetime.now().strftime("%Y-%m-%d %I:%M %p"),
        "recipients": ", ".join(clean_recipients) if clean_recipients else "No recipients configured",
        "cc": ", ".join(clean_cc) if clean_cc else "—",
        "subject": subject,
        "headline": headline,
        "taskCount": len(task_rows),
        "deliveryStatus": "Pending",
    }

    if not clean_recipients:
        log_entry["deliveryStatus"] = "Skipped (No Recipient Emails)"
        st.session_state.email_dispatch_logs.insert(0, log_entry)
        return False, "No valid recipient email IDs configured."

    smtp_cfg = get_smtp_configuration()
    if not smtp_cfg:
        log_entry["deliveryStatus"] = "Logged in Portal (SMTP Not Configured)"
        st.session_state.email_dispatch_logs.insert(0, log_entry)
        cc_note = f" (CC: {', '.join(clean_cc)})" if clean_cc else ""
        return False, f"Notification logged for {', '.join(clean_recipients)}{cc_note} (configure SMTP in Secrets for live email)."

    try:
        rows_html = "".join(
            f"<tr>"
            f"<td style='padding:8px;border:1px solid #e2e8f0;'>{t.get('university','')}</td>"
            f"<td style='padding:8px;border:1px solid #e2e8f0;'>{t.get('admissionBatch','')} ({t.get('semester','')})</td>"
            f"<td style='padding:8px;border:1px solid #e2e8f0;'><strong>{t.get('title','')}</strong></td>"
            f"<td style='padding:8px;border:1px solid #e2e8f0;'>{t.get('displayDate','')}</td>"
            f"<td style='padding:8px;border:1px solid #e2e8f0;'>{t.get('managerDeadline') or 'Pending Manager Input'}</td>"
            f"<td style='padding:8px;border:1px solid #e2e8f0;'>{t.get('status','')}</td>"
            f"</tr>"
            for t in task_rows
        )
        msg = EmailMessage()
        msg["Subject"] = subject
        msg["From"] = f"Academic Operations Portal <{smtp_cfg['from_email']}>"
        msg["To"] = ", ".join(clean_recipients)
        if clean_cc:
            msg["Cc"] = ", ".join(clean_cc)
        msg.set_content(f"{headline}\n\n{body_intro}\n\n{cta_note}\nPortal URL: https://university-academic-command-ad99.streamlit.app/\n")
        msg.add_alternative(
            f"""
            <div style="font-family:'Segoe UI',Arial,sans-serif;max-width:680px;margin:auto;padding:22px;border:1px solid #e2e8f0;border-radius:14px;background:#ffffff;">
                <h2 style="margin:0 0 8px 0;color:#1e1b4b;font-size:18px;">🎓 {headline}</h2>
                <p style="margin:0 0 14px 0;color:#334155;font-size:13px;line-height:1.5;">{body_intro}</p>
                <table style="width:100%;border-collapse:collapse;font-size:12px;margin:14px 0;">
                    <thead>
                        <tr style="background:#f1f5f9;color:#0f172a;text-align:left;">
                            <th style="padding:8px;border:1px solid #e2e8f0;">University</th>
                            <th style="padding:8px;border:1px solid #e2e8f0;">Batch / Sem</th>
                            <th style="padding:8px;border:1px solid #e2e8f0;">Assigned Task</th>
                            <th style="padding:8px;border:1px solid #e2e8f0;">Uni Deadline</th>
                            <th style="padding:8px;border:1px solid #e2e8f0;">Manager Target Date</th>
                            <th style="padding:8px;border:1px solid #e2e8f0;">Status</th>
                        </tr>
                    </thead>
                    <tbody>{rows_html}</tbody>
                </table>
                <p style="margin:14px 0;padding:10px 14px;background:#eef2ff;border-left:4px solid #4f46e5;color:#1e1b4b;font-size:12.5px;">
                    <strong>Action Required:</strong> {cta_note}<br/>
                    Portal Link: <a href="https://university-academic-command-ad99.streamlit.app/">Open University Academic Operations Portal</a>
                </p>
            </div>
            """,
            subtype="html",
        )

        if smtp_cfg["port"] == 465:
            with smtplib.SMTP_SSL(smtp_cfg["host"], 465, timeout=12) as server:
                server.login(smtp_cfg["username"], smtp_cfg["password"])
                server.send_message(msg)
        else:
            with smtplib.SMTP(smtp_cfg["host"], smtp_cfg["port"], timeout=12) as server:
                server.ehlo()
                server.starttls()
                server.ehlo()
                server.login(smtp_cfg["username"], smtp_cfg["password"])
                server.send_message(msg)

        log_entry["deliveryStatus"] = "✅ Sent Live via SMTP"
        st.session_state.email_dispatch_logs.insert(0, log_entry)
        cc_note = f" (CC: {', '.join(clean_cc)})" if clean_cc else ""
        return True, f"Email notification sent to {', '.join(clean_recipients)}{cc_note}"
    except Exception as exc:
        log_entry["deliveryStatus"] = f"❌ SMTP Error: {exc}"
        st.session_state.email_dispatch_logs.insert(0, log_entry)
        return False, f"Email dispatch error: {exc}"


# ============================================================================
# INITIAL SEED DATA
# ============================================================================
def get_initial_universities():
    return [
        {"id": "dypu", "name": "D.Y. Patil Deemed to be University, Navi Mumbai", "shortName": "DYPU", "location": "Navi Mumbai, Maharashtra", "accreditation": "NAAC A++ | UGC-DEB Entitled", "programs": ["BBA", "BCA", "MBA", "MCA"], "specializations": ["General", "Finance", "Marketing", "Human Resource", "Data Science", "IT & Systems"]},
        {"id": "jain", "name": "Jain (Deemed-to-be University), Bengaluru", "shortName": "JAIN", "location": "Bengaluru, Karnataka", "accreditation": "NAAC A++ | UGC-DEB Entitled", "programs": ["BBA", "BCA", "B.Com", "MBA", "MCA", "M.Com", "MA English", "MA JMC"], "specializations": ["General", "Finance", "Marketing", "Human Resource", "Business Analytics", "Information Technology"]},
        {"id": "muj", "name": "Manipal University Jaipur", "shortName": "MUJ", "location": "Jaipur, Rajasthan", "accreditation": "NAAC A+ | UGC-DEB Entitled", "programs": ["BBA", "BCA", "B.Com", "MBA", "MCA", "M.Com", "MA JMC"], "specializations": ["General", "Finance", "Marketing", "Analytics & Data Science", "Journalism & Mass Comm"]},
        {"id": "smu", "name": "Sikkim Manipal University", "shortName": "SMU", "location": "Gangtok, Sikkim", "accreditation": "NAAC A+ | UGC-DEB Entitled", "programs": ["BA", "B.Com", "MBA", "MCA", "M.Com", "MA English", "MA Sociology", "MA Political Science"], "specializations": ["General", "Finance", "Marketing", "HRM", "English", "Sociology", "Political Science"]},
        {"id": "svu", "name": "Sri Venkateswara University (CDOE), Tirupati", "shortName": "SVU", "location": "Tirupati, Andhra Pradesh", "accreditation": "NAAC A+ (3.31) | UGC-DEB Recognised", "programs": ["BA", "B.Com", "M.Com", "MA Economics", "MA English", "M.Sc Mathematics"], "specializations": ["General", "Accounting & Taxation", "Applied Economics", "Literature", "Pure Mathematics"]},
        {"id": "kuk", "name": "Kurukshetra University (CDOE)", "shortName": "KUK", "location": "Kurukshetra, Haryana", "accreditation": "NAAC A++ | UGC-DEB Entitled", "programs": ["BA", "B.Com", "BBA", "BCA", "B.Sc", "MBA", "MCA", "M.Com", "MA Mass Comm", "MA English", "MA Political Science", "M.Sc Geography"], "specializations": ["General", "Financial Management", "International Business", "Computer Applications", "Mass Communication"]},
        {"id": "vgu", "name": "Vivekananda Global University", "shortName": "VGU", "location": "Jaipur, Rajasthan", "accreditation": "NAAC A+ | UGC-DEB Entitled", "programs": ["BA", "BBA", "BCA", "MBA", "MCA", "M.Sc Mathematics", "MA English", "MA JMC"], "specializations": ["General", "Finance", "Marketing", "Data Science", "Journalism & Mass Comm"]},
        {"id": "vistas", "name": "VISTAS (Vels Institute of Science, Technology & Advanced Studies)", "shortName": "VISTAS", "location": "Chennai, Tamil Nadu", "accreditation": "NAAC A | UGC-DEB Approved", "programs": ["BBA", "BCA", "B.Com", "BA English", "BA Economics", "MBA", "MCA"], "specializations": ["General", "Logistics & Supply Chain", "Business Analytics", "Finance", "Economics"]},
        {"id": "cutn", "name": "Central University of Tamil Nadu (CDOE)", "shortName": "CUTN", "location": "Thiruvarur, Tamil Nadu", "accreditation": "Central University | UGC-DEB Approved", "programs": ["BBA", "B.Com", "B.Sc", "MA English", "MA Economics", "M.Com", "M.Sc Mathematics"], "specializations": ["General", "Commerce", "Applied Economics", "Literature", "Pure Mathematics"]},
    ]


def get_initial_activities():
    return [
        {"id": "dypu-s1-1", "university": "D.Y. Patil Deemed to be University, Navi Mumbai", "admissionBatch": "Jan 2027", "academicSession": "Jan 2027 – June 2027", "program": "MBA", "specialization": "General", "semester": "Sem 1", "department": "LMS Operations", "category": "Orientation & Onboarding", "title": "Orientation Session & New LMS Access (Within 48 Hrs of Fee/Doc Verification)", "startDate": "2027-01-05", "endDate": "2027-01-31", "displayDate": "January 2027 (LMS within 48 Hours)", "status": "Completed", "owner": "LMS Manager", "notes": "Subject to receipt of all mandatory documents, fee payment & eligibility norms.", "deptPlans": [], "closureProof": None},
        {"id": "dypu-s1-2", "university": "D.Y. Patil Deemed to be University, Navi Mumbai", "admissionBatch": "Jan 2027", "academicSession": "Jan 2027 – June 2027", "program": "MBA", "specialization": "General", "semester": "Sem 1", "department": "Online Session Dept", "category": "Live Online Sessions / PCP", "title": "Live Online Sessions & Discussion Forums", "startDate": "2027-02-01", "endDate": "2027-05-10", "displayDate": "Feb 2027 to May 2027", "status": "In Progress", "owner": "Online Session Manager", "notes": "Weekend live lectures & moderated discussion forums as per website schedule.", "deptPlans": [], "closureProof": None},
        {"id": "dypu-s1-3", "university": "D.Y. Patil Deemed to be University, Navi Mumbai", "admissionBatch": "Jan 2027", "academicSession": "Jan 2027 – June 2027", "program": "MBA", "specialization": "General", "semester": "Sem 1", "department": "Exam Department", "category": "Internal Marks / CIA / Assignments", "title": "Continuous Internal Evaluation (CIA) Assignment Submission Cutoff", "startDate": "2027-04-15", "endDate": "2027-05-14", "displayDate": "Submission Before 14th May 2027", "status": "Action Required", "owner": "Exam Manager", "notes": "Hard deadline for Sem 1 CIA assignments on LMS before end-term exam hall ticket generation.", "deptPlans": [], "closureProof": None},
        {"id": "dypu-s1-4", "university": "D.Y. Patil Deemed to be University, Navi Mumbai", "admissionBatch": "Jan 2027", "academicSession": "Jan 2027 – June 2027", "program": "MBA", "specialization": "General", "semester": "Sem 1", "department": "Exam Department", "category": "Term-End Examinations", "title": "1st Semester End Online Examinations", "startDate": "2027-05-15", "endDate": "2027-05-31", "displayDate": "15th May 2027 – 31st May 2027", "status": "Planned", "owner": "Exam Manager", "notes": "AI-proctored online examination window for Jan 2027 Sem 1 cohort.", "deptPlans": [], "closureProof": None},
        {"id": "svu-s1-1", "university": "Sri Venkateswara University (CDOE), Tirupati", "admissionBatch": "July 2026", "academicSession": "July 2026 – June 2027", "program": "M.Com", "specialization": "Accounting & Taxation", "semester": "Sem 1", "department": "LMS Operations", "category": "Orientation & Onboarding", "title": "Commencement of Semester-I & PG Orientation / Induction", "startDate": "2026-10-17", "endDate": "2026-10-17", "displayDate": "17th October 2026", "status": "Completed", "owner": "LMS Manager", "notes": "Mandatory orientation and induction for all PG programs.", "deptPlans": [], "closureProof": None},
        {"id": "svu-s1-2", "university": "Sri Venkateswara University (CDOE), Tirupati", "admissionBatch": "July 2026", "academicSession": "July 2026 – June 2027", "program": "M.Com", "specialization": "Accounting & Taxation", "semester": "Sem 1", "department": "Online Session Dept", "category": "Live Online Sessions / PCP", "title": "Commencement to Completion of PCP Live Academic Classes", "startDate": "2026-10-23", "endDate": "2027-01-31", "displayDate": "23rd Oct 2026 – 31st Jan 2027", "status": "In Progress", "owner": "Online Session Manager", "notes": "Personal Contact Program (PCP) live online sessions + expert sessions on LMS.", "deptPlans": [], "closureProof": None},
        {"id": "svu-s1-4", "university": "Sri Venkateswara University (CDOE), Tirupati", "admissionBatch": "July 2026", "academicSession": "July 2026 – June 2027", "program": "M.Com", "specialization": "Accounting & Taxation", "semester": "Sem 1", "department": "Exam Department", "category": "Term-End Examinations", "title": "Sem-I Term End Online Examination & Result Declaration", "startDate": "2027-03-03", "endDate": "2027-04-20", "displayDate": "Exams: 03 Mar 2027 | Results: 20 Apr 2027", "status": "Planned", "owner": "Exam Manager", "notes": "Mock test: 27 Feb 2027; Sem 2 tentative start: 21st March 2027.", "deptPlans": [], "closureProof": None},
    ]


def get_initial_depository():
    return [
        {"id": "dep-dypu-jan27", "university": "D.Y. Patil Deemed to be University, Navi Mumbai", "admissionBatch": "Jan 2027 & July 2026", "academicSession": "Jan 2027 – June 2027", "semester": "Sem 1 to Sem 6", "fileName": "Academic Calendar (Jan 27).pdf", "sourceType": "PDF Upload", "sourceUrl": "local://Academic Calendar (Jan 27).pdf", "uploadedBy": "Admin Portal Manager", "uploadedAt": "2026-12-08 10:15 AM", "extractedCount": 4, "status": "Verified & Archived", "linkedReports": []},
        {"id": "dep-svu-jul26", "university": "Sri Venkateswara University (CDOE), Tirupati", "admissionBatch": "July 2026", "academicSession": "July 2026 – June 2027", "semester": "Sem 1 to Sem 4", "fileName": "SVU Academic Callender (1).pdf", "sourceType": "PDF Upload", "sourceUrl": "local://SVU Academic Callender (1).pdf", "uploadedBy": "Admin Portal Manager", "uploadedAt": "2026-12-08 10:30 AM", "extractedCount": 3, "status": "Verified & Archived", "linkedReports": []},
        {"id": "dep-kuk-2026", "university": "Kurukshetra University (CDOE)", "admissionBatch": "July 2026 & Jan 2026", "academicSession": "July 2026 – June 2027", "semester": "Sem 1 & Sem 2", "fileName": "KUK_Jan and July 26.pdf", "sourceType": "Google Drive Sync", "sourceUrl": "https://drive.google.com/drive/folders/kuk-cdoe-2026", "uploadedBy": "Admin Portal Manager", "uploadedAt": "2026-12-08 10:42 AM", "extractedCount": 2, "status": "Pending Full Extraction", "linkedReports": []},
    ]


# ============================================================================
# SESSION STATE INITIALIZATION
# ============================================================================
if "authorized_users" not in st.session_state:
    st.session_state.authorized_users = get_initial_users()
if "current_user" not in st.session_state:
    st.session_state.current_user = None
if "otp_challenge" not in st.session_state:
    st.session_state.otp_challenge = None
if "universities" not in st.session_state:
    st.session_state.universities = get_initial_universities()
if "activities" not in st.session_state:
    st.session_state.activities = get_initial_activities()
if "depository" not in st.session_state:
    st.session_state.depository = get_initial_depository()
if "extracted_preview" not in st.session_state:
    st.session_state.extracted_preview = []
if "closed_sessions" not in st.session_state:
    st.session_state.closed_sessions = {}
if "active_stage_idx" not in st.session_state:
    st.session_state.active_stage_idx = 0
if "notification_rules" not in st.session_state:
    st.session_state.notification_rules = {
        "LMS Operations": [u["email"] for u in st.session_state.authorized_users if u["role"] == "LMS_MANAGER"],
        "Online Session Dept": [u["email"] for u in st.session_state.authorized_users if u["role"] == "SESSION_MANAGER"],
        "Exam Department": [u["email"] for u in st.session_state.authorized_users if u["role"] == "EXAM_MANAGER"],
        "Academic Audit": [u["email"] for u in st.session_state.authorized_users if u["role"] == "AUDITOR"],
        "ADMIN_UPDATES": [u["email"] for u in st.session_state.authorized_users if u["role"] == "ADMIN_PORTAL_MANAGER"],
    }
if "notification_cc_rules" not in st.session_state:
    default_admin_cc = [u["email"] for u in st.session_state.authorized_users if u["role"] == "ADMIN_PORTAL_MANAGER"]
    st.session_state.notification_cc_rules = {
        "LMS Operations": list(default_admin_cc),
        "Online Session Dept": list(default_admin_cc),
        "Exam Department": list(default_admin_cc),
        "Academic Audit": list(default_admin_cc),
        "ALLIANCE_PARTNER": list(default_admin_cc),
        "ADMIN_UPDATES": [],
    }
if "email_dispatch_logs" not in st.session_state:
    st.session_state.email_dispatch_logs = []
if "alliance_partners" not in st.session_state:
    st.session_state.alliance_partners = {
        "DEFAULT_ALLIANCE": ["alliance.coord@university-ops.edu.in"],
        "D.Y. Patil Deemed to be University, Navi Mumbai": ["alliance.dypu@university-ops.edu.in"],
        "Sri Venkateswara University (CDOE), Tirupati": ["alliance.svu@university-ops.edu.in"],
        "Kurukshetra University (CDOE)": ["alliance.kuk@university-ops.edu.in"],
        "Central University of Tamil Nadu (CDOE)": ["alliance.cutn@university-ops.edu.in"],
        "VISTAS (Vels Institute of Science, Technology & Advanced Studies)": ["alliance.vistas@university-ops.edu.in"],
        "Jain (Deemed-to-be University), Bengaluru": ["alliance.jain@university-ops.edu.in"],
        "Manipal University Jaipur": ["alliance.muj@university-ops.edu.in"],
        "Sikkim Manipal University": ["alliance.smu@university-ops.edu.in"],
        "Vivekananda Global University": ["alliance.vgu@university-ops.edu.in"],
    }
if "alliance_reminder_tracker" not in st.session_state:
    today_iso = date.today().isoformat()
    st.session_state.alliance_reminder_tracker = {
        f"{u['name']}||July 2026": {
            "university": u["name"],
            "intakeBatch": "July 2026",
            "allianceEmails": ", ".join(get_alliance_partners_for_uni(u["name"])),
            "lastSentDate": today_iso,
            "nextReminderDate": today_iso,
            "reminderCount": 1,
            "status": "Awaiting Official Calendar Update",
        }
        for u in st.session_state.universities
        if u["name"] not in {"D.Y. Patil Deemed to be University, Navi Mumbai", "Sri Venkateswara University (CDOE), Tirupati"}
    }
if "office_departments" not in st.session_state:
    st.session_state.office_departments = [
        {
            "name": "LMS Operations",
            "stepTitle": "Stage 1: LMS Setup & Content",
            "leadName": "Sneha Deshmukh",
            "designation": "LMS Lead",
            "email": "lms.manager@university-ops.edu.in",
            "ccEmails": ["sandeep.shrivastava@university-ops.edu.in", "ops.escalation@university-ops.edu.in"],
        },
        {
            "name": "Online Session Dept",
            "stepTitle": "Stage 2: Live Classes & PCP",
            "leadName": "Anand Kulkarni",
            "designation": "Academic Delivery Lead",
            "email": "session.manager@university-ops.edu.in",
            "ccEmails": ["sandeep.shrivastava@university-ops.edu.in", "faculty.desk@university-ops.edu.in"],
        },
        {
            "name": "Exam Department",
            "stepTitle": "Stage 3: CIA & Final Exams",
            "leadName": "Prof. Meera Nair",
            "designation": "Controller of Examinations",
            "email": "exam.manager@university-ops.edu.in",
            "ccEmails": ["sandeep.shrivastava@university-ops.edu.in", "exam.audit@university-ops.edu.in"],
        },
    ]
if "master_cc_bank" not in st.session_state:
    st.session_state.master_cc_bank = [
        {"id": "cc-1", "name": "Dr. Sandeep Shrivastava", "designation": "Associate Director", "email": "sandeep.shrivastava@university-ops.edu.in"},
        {"id": "cc-2", "name": "Academic Operations Escalation", "designation": "Central PMO", "email": "ops.escalation@university-ops.edu.in"},
        {"id": "cc-3", "name": "Faculty & PCP Coordination", "designation": "Academic Delivery", "email": "faculty.desk@university-ops.edu.in"},
        {"id": "cc-4", "name": "Exam & Compliance Audit", "designation": "Quality & Audit", "email": "exam.audit@university-ops.edu.in"},
        {"id": "cc-5", "name": "University Alliance Desk", "designation": "Partner Relations", "email": "alliance.coord@university-ops.edu.in"},
    ]


# ============================================================================
# VIEW 1: CREDENTIAL-BASED OTP LOGIN GATEWAY
# ============================================================================
try:
    if hasattr(st, "user") and getattr(st.user, "is_logged_in", False) and st.session_state.current_user is None:
        oidc_email = getattr(st.user, "email", "")
        matched_oidc = find_authorized_user(oidc_email)
        if matched_oidc:
            st.session_state.current_user = {
                **matched_oidc,
                "roleLabel": ROLE_PERMISSIONS[matched_oidc["role"]]["label"],
                "authMethod": "Institutional OIDC SSO",
            }
except Exception:
    pass

if st.session_state.current_user is None:
    st.markdown(
        """
        <div class="main-header">
            <h2>🎓 Multi-University Academic Operations &amp; Depository (v4.0)</h2>
            <p>Dr. Sandeep Shrivastava (Associate Director) &nbsp;|&nbsp; Credential-Verified OTP Access &amp; Automated SLA Governance</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    col_guide, col_auth = st.columns([1.05, 1.15], gap="large")
    with col_guide:
        with st.container(border=True):
            st.markdown("#### 🛡️ Login & Access Guidelines")
            st.markdown(
                "1. **Registered Institutional ID Only:** Enter your pre-authorized official email ID (or registered mobile number) to request a login code.\n\n"
                "2. **6-Digit One-Time Password (OTP):** Click **Send 6-Digit Verification OTP** and check your inbox (or Spam/Updates folder). Each OTP is valid for **5 minutes**.\n\n"
                "3. **Role-Based Workspace Routing:** Upon verification, you are automatically routed to your assigned operational module (*LMS Operations*, *Online Session Dept*, *Exam Department*, or *Academic Operations*).\n\n"
                "4. **Access & Troubleshooting:** If you see an *Access Denied* message or need university/department permissions updated, contact your **Associate Director / Admin Portal Manager**."
            )

    with col_auth:
        st.subheader("Academic Operations Team Login")
        st.info("🎓 **Multi-University Academic Operations Portal (`v4.0`)**")

        identifier = st.text_input(
            "Registered Email ID or Mobile Number",
            value=st.session_state.authorized_users[0]["email"] if st.session_state.authorized_users else "sandeep.shrivastava@university-ops.edu.in",
            placeholder="Enter your authorized email or +91 mobile number",
        )

        if st.button("Send 6-Digit Verification OTP", type="primary", use_container_width=True):
            matched_user = find_authorized_user(identifier)
            if not matched_user:
                st.error("Access Denied: This email/mobile is not registered or is inactive. Contact your Admin Portal Manager.")
            else:
                code = f"{random.randint(100000, 999999)}"
                with st.spinner(f"Dispatching 6-digit OTP to {matched_user['email']}..."):
                    sent_live, status_msg = dispatch_otp_code(matched_user, code)
                st.session_state.otp_challenge = {
                    "user": matched_user,
                    "code": code,
                    "expires_at": datetime.now() + timedelta(minutes=5),
                    "sent_live": sent_live,
                    "status_msg": status_msg,
                }
                st.rerun()

        challenge = st.session_state.otp_challenge
        if challenge:
            u_rec = challenge["user"]
            role_lbl = ROLE_PERMISSIONS[u_rec["role"]]["label"]
            u_dept_lbl = ", ".join(ROLE_PERMISSIONS[u_rec["role"]]["allowed_departments"]) or "Academic Audit"
            if challenge["sent_live"]:
                st.success(f"✅ **{challenge['status_msg']}** (**{u_rec['name']}** • {u_dept_lbl}). Check your Inbox / Spam folder.")
            else:
                st.info(
                    f"🔐 **Verified Credential:** **{u_rec['name']}** ({u_dept_lbl})  \n"
                    f"Your 6-Digit Verification OTP is: **`{challenge['code']}`**  \n"
                    f"*{challenge['status_msg']}*"
                )

            entered_otp = st.text_input("Enter 6-Digit OTP", max_chars=6, placeholder="6-digit code")
            c_v1, c_v2 = st.columns([1.4, 0.6])
            if c_v1.button("Verify OTP & Enter Portal", type="primary", use_container_width=True):
                if datetime.now() > challenge["expires_at"]:
                    st.error("OTP expired. Please request a new OTP.")
                    st.session_state.otp_challenge = None
                elif entered_otp.strip() == challenge["code"]:
                    st.session_state.current_user = {**u_rec, "roleLabel": role_lbl, "authMethod": "6-Digit OTP Verified"}
                    st.session_state.otp_challenge = None
                    if u_rec["role"] in ["LMS_MANAGER", "SESSION_MANAGER", "EXAM_MANAGER"]:
                        st.session_state.active_stage_idx = 3
                    elif u_rec["role"] == "AUDITOR":
                        st.session_state.active_stage_idx = 1
                    else:
                        st.session_state.active_stage_idx = 0
                    st.rerun()
                else:
                    st.error("Invalid OTP code. Please check the 6-digit code and try again.")
            if c_v2.button("Reset", use_container_width=True):
                st.session_state.otp_challenge = None
                st.rerun()
    st.stop()


# ============================================================================
# VIEW 2: AUTHENTICATED PORTAL WORKSPACE (STRICT CREDENTIAL RIGHTS ENFORCED)
# ============================================================================
user = st.session_state.current_user
perms = ROLE_PERMISSIONS[user["role"]]
allowed_unis = user.get("allowed_universities", ["ALL"])


def can_user_edit_activity(activity_item: dict) -> bool:
    if "ALL" not in allowed_unis and activity_item["university"] not in allowed_unis:
        return False
    if perms["can_edit_all_depts"]:
        return True
    dept = activity_item.get("department", "")
    if user["role"] == "AUDITOR":
        return dept == "Academic Audit"
    return dept in perms["allowed_departments"]


STAGE_NAV_ITEMS = [
    (0, "1️⃣ Upload & Extract"),
    (1, "2️⃣ Calendar Index"),
    (2, "3️⃣ Schedule & Bridge"),
    (3, "4️⃣ LMS → Session → Exam"),
    (4, "5️⃣ HOD Closure & SLA"),
    (5, "6️⃣ Central Depository"),
    (6, "🔐 Users & SSO Rights"),
]

with st.sidebar:
    display_user_name = user["name"].strip()
    if display_user_name.lower() == "sandeep shrivastava":
        display_user_name = "Dr. Sandeep Shrivastava"
    st.markdown(f"### 👤 {display_user_name}")
    st.markdown(f"<div class='sidebar-role-badge'>🛡️ {user['roleLabel']}</div>", unsafe_allow_html=True)
    st.caption(f"Email: `{user['email']}`")
    st.caption(f"**Dept:** {', '.join(perms['allowed_departments']) if perms['allowed_departments'] else 'Read-Only Audit'}")

    st.divider()
    st.markdown("#### 🧭 Workspace Navigation")
    stage_indices = [item[0] for item in STAGE_NAV_ITEMS]
    stage_labels_map = {item[0]: item[1] for item in STAGE_NAV_ITEMS}
    current_idx_pos = stage_indices.index(st.session_state.active_stage_idx) if st.session_state.active_stage_idx in stage_indices else 0
    chosen_stage = st.radio(
        "Select Module",
        options=stage_indices,
        index=current_idx_pos,
        format_func=lambda idx: stage_labels_map[idx],
        label_visibility="collapsed",
    )
    if chosen_stage != st.session_state.active_stage_idx:
        st.session_state.active_stage_idx = chosen_stage
        st.rerun()

    st.divider()
    if st.button("🚪 Sign Out", use_container_width=True):
        st.session_state.current_user = None
        st.session_state.otp_challenge = None
        st.rerun()

st.markdown(
    f"""
    <div class="main-header">
        <h2>🎓 Multi-University Academic Operations &amp; Depository ({len(st.session_state.universities)} Universities Active)</h2>
        <p><strong>Dr. Sandeep Shrivastava</strong> (Associate Director) &nbsp;|&nbsp; Active Role: <strong>{user['roleLabel']}</strong> &nbsp;|&nbsp; v4.0 Fuzzy Date &amp; Office CC Engine</p>
    </div>
    """,
    unsafe_allow_html=True,
)

permitted_uni_names = [u["name"] for u in st.session_state.universities if "ALL" in allowed_unis or u["name"] in allowed_unis]
uni_options = (["All"] + permitted_uni_names) if len(permitted_uni_names) > 1 else permitted_uni_names
default_uni_idx = uni_options.index(st.session_state.pop("jump_to_uni")) if st.session_state.get("jump_to_uni") in uni_options else 0

batches = ["All"] + sorted(list({a["admissionBatch"] for a in st.session_state.activities}))
programs = ["All"] + sorted(list({a["program"] for a in st.session_state.activities}.union({p for u in st.session_state.universities for p in u.get("programs", [])})))
depts = ["All"] + [d["name"] for d in st.session_state.office_departments]

with st.container(border=True):
    tf1, tf2, tf3, tf4, tf5, tf6 = st.columns([1.7, 1.15, 1.1, 1.25, 1.1, 1.2])
    sel_uni = tf1.selectbox("🏛️ University", uni_options, index=default_uni_idx)
    sel_batch = tf2.selectbox("📅 Batch", batches)
    sel_program = tf3.selectbox("🎓 Program", programs)
    sel_dept = tf4.selectbox("🏢 Department", depts)
    sel_status = tf5.selectbox("📌 Status", ["All"] + ALL_STATUS_OPTIONS)
    search_q = tf6.text_input("🔎 Search", placeholder="CIA, PCP, Bridge...")

filtered_activities = []
for a in st.session_state.activities:
    if "ALL" not in allowed_unis and a["university"] not in allowed_unis:
        continue
    if sel_uni != "All" and a["university"] != sel_uni:
        continue
    if sel_batch != "All" and a["admissionBatch"] != sel_batch:
        continue
    if sel_dept != "All" and a["department"] != sel_dept:
        continue
    if sel_program != "All" and a["program"] != sel_program:
        continue
    if sel_status != "All" and a["status"] != sel_status:
        continue
    if search_q.strip():
        q = search_q.lower()
        if q not in a["title"].lower() and q not in a["university"].lower() and q not in (a.get("notes") or "").lower():
            continue
    filtered_activities.append(a)

filtered_activities.sort(key=lambda x: x["startDate"])

closed_act_count = sum(1 for a in filtered_activities if a["status"] in ["Closed / Verified", "Completed"])
k1, k2, k3, k4, k5 = st.columns(5)
k1.metric("Planned Milestones", len(filtered_activities))
k2.metric("Live / PCP Blocks", sum(1 for a in filtered_activities if a["category"] in ["Live Online Sessions / PCP", "Orientation & Onboarding"]))
k3.metric("CIA / Internal Marks", sum(1 for a in filtered_activities if a["category"] == "Internal Marks / CIA / Assignments"))
k4.metric("Closed / Verified", f"{closed_act_count}/{len(filtered_activities)}")
k5.metric("Depository Vault Docs", len(st.session_state.depository))

st.divider()
active_stage = st.session_state.active_stage_idx


# ============================================================================
# STAGE 1 (idx=0): CALENDAR UPLOAD & AUTO-EXTRACTION
# ============================================================================
if active_stage == 0:
    st.subheader("Step 1 of 6: Academic Calendar Upload & Auto-Extraction")
    if not perms["can_upload_calendar"]:
        st.warning(f"🔒 **Permission Restricted:** Your role (**{user['roleLabel']}**) cannot upload master calendars.")
    else:
        col_left, col_right = st.columns([1.1, 1.1], gap="large")
        with col_left:
            uni_choices = (
                ["-- Auto-Detect from Document / Link --"]
                + [u["name"] for u in st.session_state.universities]
                + ["+ Add New University...", "- Remove a University..."]
            )
            preset_u = st.session_state.pop("preset_upload_uni", None)
            default_u_idx = uni_choices.index(preset_u) if preset_u in uni_choices else 0
            chosen_uni = st.selectbox("1️⃣ Select University (Add / Remove University)", uni_choices, index=default_u_idx)

            if chosen_uni == "+ Add New University...":
                with st.form("add_uni_inline_form"):
                    st.markdown("#### Onboard New Partner University")
                    new_u_name = st.text_input("University Full Name*", placeholder="e.g., Amity University Online, Noida")
                    c_u1, c_u2 = st.columns(2)
                    new_u_short = c_u1.text_input("Short Code", placeholder="e.g., Amity Online")
                    new_u_loc = c_u2.text_input("Location", placeholder="City, State")
                    new_u_progs = st.text_input("Programs (comma-separated)", value="MBA, MCA, BBA, BCA")
                    if st.form_submit_button("Register University", type="primary"):
                        if new_u_name.strip():
                            st.session_state.universities.append(
                                {
                                    "id": f"uni-{int(datetime.now().timestamp())}",
                                    "name": new_u_name.strip(),
                                    "shortName": new_u_short.strip() or new_u_name[:12],
                                    "location": new_u_loc.strip() or "India",
                                    "accreditation": "UGC-DEB Approved",
                                    "programs": [p.strip() for p in new_u_progs.split(",") if p.strip()],
                                    "specializations": ["General", "Finance", "Marketing", "Data Science"],
                                }
                            )
                            st.session_state["preset_upload_uni"] = new_u_name.strip()
                            st.success(f"Onboarded '{new_u_name.strip()}'!")
                            st.rerun()

            elif chosen_uni == "- Remove a University...":
                with st.form("remove_uni_inline_form"):
                    st.markdown("#### 🗑️ Remove University from Registry")
                    removable_unis = [u["name"] for u in st.session_state.universities]
                    if removable_unis:
                        uni_to_remove = st.selectbox("Select University to Remove", removable_unis)
                        also_purge_records = st.checkbox("Also remove its scheduled milestones & depository records", value=True)
                        if st.form_submit_button("Confirm Remove University", type="primary"):
                            st.session_state.universities = [u for u in st.session_state.universities if u["name"] != uni_to_remove]
                            if also_purge_records:
                                st.session_state.activities = [a for a in st.session_state.activities if a["university"] != uni_to_remove]
                                st.session_state.depository = [d for d in st.session_state.depository if d["university"] != uni_to_remove]
                            st.success(f"Removed '{uni_to_remove}' from the university list!")
                            st.rerun()

            c1, c2 = st.columns(2)
            picked_batch = c1.selectbox("2️⃣ Admission Batch", ["Auto-Detect from Calendar", "July 2026", "Jan 2027", "Jan 2026", "July 2025", "July 2027"])
            ext_batch = "July 2026" if picked_batch == "Auto-Detect from Calendar" else picked_batch
            ext_session = c2.text_input("3️⃣ Academic Session", value="Auto-Detect per Semester (2026–2028)" if picked_batch == "Auto-Detect from Calendar" else f"{ext_batch} Session")
            auto_segregate = st.checkbox("🔀 Auto-Segregate All Semesters, Batches & Academic Years from File", value=True)

            c3, c4, c5 = st.columns(3)
            selected_uni_obj = next((u for u in st.session_state.universities if u["name"] == chosen_uni), None)
            if selected_uni_obj and selected_uni_obj.get("programs"):
                prog_choices = ["Auto-Detect from Calendar"] + selected_uni_obj["programs"] + ["+ Custom Program..."]
                picked_prog = c3.selectbox("4️⃣ Program", prog_choices)
                ext_prog = c3.text_input("Custom Program Name", value="") if picked_prog == "+ Custom Program..." else ("" if picked_prog == "Auto-Detect from Calendar" else picked_prog)
            else:
                picked_prog = c3.selectbox("4️⃣ Program", ["Auto-Detect from Calendar", "MBA", "MCA", "BBA", "BCA", "B.Com", "M.Com", "BA", "B.Sc", "+ Custom Program..."])
                ext_prog = c3.text_input("Custom Program Name", value="") if picked_prog == "+ Custom Program..." else ("" if picked_prog == "Auto-Detect from Calendar" else picked_prog)
            ext_spec = c4.text_input("5️⃣ Specialization", value="General")
            picked_sem = c5.selectbox("6️⃣ Semester", ["Auto-Detect All Semesters", "Sem 1", "Sem 2", "Sem 3", "Sem 4", "Sem 5", "Sem 6"])
            ext_sem = "Sem 1" if picked_sem == "Auto-Detect All Semesters" else picked_sem

            source_mode = st.radio("7️⃣ Calendar Source", ["Upload Calendar File", "Google Drive Link"], horizontal=True)
            uploaded_cal_file = None
            gdrive_url = ""
            if source_mode == "Upload Calendar File":
                uploaded_cal_file = st.file_uploader(
                    "Upload University Calendar (PDF, Word, Excel, CSV, TXT, JPG/PNG/TIFF, ZIP)",
                    type=["pdf", "doc", "docx", "xlsx", "xls", "csv", "txt", "jpg", "jpeg", "png", "webp", "bmp", "tif", "tiff", "zip"],
                )
            else:
                gdrive_url = st.text_input("Google Drive File or Shared Folder URL", placeholder="https://drive.google.com/file/d/... or /folders/...")

            raw_cal_text = st.text_area("Extracted / Pasted Calendar Text", value=st.session_state.get("sample_cal_txt", ""), height=110)

            if st.button("⚡ Run Auto-Extraction Engine", type="primary", use_container_width=True):
                file_text = extract_text_from_uploaded_file(uploaded_cal_file)
                drive_fetched_text = ""
                if source_mode == "Google Drive Link" and gdrive_url.strip():
                    ok_drive, fetched_body = fetch_public_google_sheet_or_doc(gdrive_url)
                    if ok_drive:
                        drive_fetched_text = fetched_body
                combined_text = "\n".join([t for t in [file_text, drive_fetched_text, raw_cal_text, gdrive_url] if t.strip()])
                src_label = uploaded_cal_file.name if uploaded_cal_file else (gdrive_url if gdrive_url else "Manual Calendar Text")
                target_u = "" if chosen_uni in ["-- Auto-Detect from Document / Link --", "+ Add New University...", "- Remove a University..."] else chosen_uni
                meta_payload = {
                    "university": target_u,
                    "admissionBatch": ext_batch,
                    "academicSession": ext_session,
                    "auto_segregate_batches": auto_segregate,
                    "auto_detect_semester": (picked_sem == "Auto-Detect All Semesters"),
                    "program": ext_prog,
                    "auto_detect_program": (picked_prog == "Auto-Detect from Calendar"),
                    "specialization": ext_spec,
                    "semester": ext_sem,
                }
                st.session_state.extracted_preview = run_calendar_extraction(combined_text, meta_payload, src_label)
                detected_batches_summary = sorted(list({x["admissionBatch"] for x in st.session_state.extracted_preview}))
                st.session_state["last_extract_source"] = {
                    "fileName": uploaded_cal_file.name if uploaded_cal_file else f"GDrive_Import_{'_'.join(detected_batches_summary).replace(' ', '_')}.pdf",
                    "sourceType": "Google Drive Sync" if source_mode == "Google Drive Link" else "File Upload",
                    "sourceUrl": gdrive_url if source_mode == "Google Drive Link" else f"local://{uploaded_cal_file.name if uploaded_cal_file else 'calendar.pdf'}",
                }
                st.success(f"Extracted {len(st.session_state.extracted_preview)} milestones for {st.session_state.extracted_preview[0]['university']}!")

        with col_right:
            st.markdown("#### Extracted Milestones Preview")
            preview_list = st.session_state.extracted_preview
            if not preview_list:
                st.info("Upload a calendar file or paste a Google Drive link on the left to preview extracted milestones.")
            else:
                for item in preview_list:
                    st.markdown(f"**`[{item['admissionBatch']} • {item['semester']}]` [{item['department']}]** {item['title']}  \n📅 `{item['displayDate']}` • 🗓️ `{item['academicSession']}`")
                    st.divider()

                sync_mode = st.radio(
                    "Sync Mode (Add vs. Replace Existing Content)",
                    ["➕ Append / Add New Milestones (Keep Existing)", "🔄 Replace Existing Milestones for Matching University / Batch / Semester"],
                    horizontal=True,
                )
                auto_email_managers = st.checkbox("📧 Send Selective SLA Commitment Emails (with Reporting Manager CC) for this University", value=True)
                extracted_depts_present = sorted(list({x["department"] for x in preview_list}))
                selected_notify_depts = []
                notify_alliance_on_sync = True
                if auto_email_managers:
                    sel_em_c1, sel_em_c2 = st.columns([1.6, 1.0])
                    selected_notify_depts = sel_em_c1.multiselect(
                        "Select Departments to Notify for this University",
                        options=extracted_depts_present,
                        default=extracted_depts_present,
                        key="step1_selective_depts",
                    )
                    notify_alliance_on_sync = sel_em_c2.checkbox(
                        "🤝 Also Notify University Alliance Partner",
                        value=True,
                        key="step1_notify_alliance",
                    )

                c_s1, c_s2 = st.columns([1.6, 0.7])
                if c_s1.button("✅ Sync to Master Schedule & Notify Selected", type="primary", use_container_width=True):
                    target_u = preview_list[0]["university"]
                    if target_u and target_u != "Unassigned University (Select from Dropdown)" and not any(u["name"] == target_u for u in st.session_state.universities):
                        st.session_state.universities.append(
                            {
                                "id": f"uni-{int(datetime.now().timestamp())}",
                                "name": target_u,
                                "shortName": "".join(w[0] for w in target_u.split()[:4]).upper() or target_u[:8],
                                "location": "India",
                                "accreditation": "UGC-DEB Approved",
                                "programs": sorted(list({p for x in preview_list for p in (x.get("detectedPrograms") or [x["program"]])})),
                                "specializations": ["General"],
                            }
                        )
                    if sync_mode.startswith("🔄"):
                        incoming_keys = {(x["university"], x["admissionBatch"], x["semester"]) for x in preview_list}
                        st.session_state.activities = [a for a in st.session_state.activities if (a["university"], a["admissionBatch"], a["semester"]) not in incoming_keys]

                    for task_item in preview_list:
                        task_item.setdefault("managerDeadline", "")
                        task_item.setdefault("managerRemark", "")
                        task_item["assignedBy"] = f"{user['name']} ({user['roleLabel']})"
                        task_item["assignedAt"] = datetime.now().strftime("%Y-%m-%d %I:%M %p")

                    st.session_state.activities = preview_list + st.session_state.activities
                    src_meta = st.session_state.get("last_extract_source", {"fileName": "Uploaded_Calendar.pdf", "sourceType": "File Upload", "sourceUrl": "local://calendar.pdf"})
                    batches_in_ext = sorted(list({x["admissionBatch"] for x in preview_list}))
                    for b_lbl in batches_in_ext:
                        b_rows = [x for x in preview_list if x["admissionBatch"] == b_lbl]
                        sems_covered = sorted(list({x["semester"] for x in b_rows}))
                        sem_range_lbl = f"{sems_covered[0]} to {sems_covered[-1]}" if len(sems_covered) > 1 else sems_covered[0]
                        sess_range_lbl = " & ".join(sorted(list({x["academicSession"] for x in b_rows})))
                        new_dep_entry = {
                            "id": f"dep-{int(datetime.now().timestamp())}-{b_lbl.replace(' ', '')}",
                            "university": target_u,
                            "admissionBatch": b_lbl,
                            "academicSession": sess_range_lbl,
                            "semester": sem_range_lbl,
                            "fileName": src_meta["fileName"],
                            "sourceType": src_meta["sourceType"],
                            "sourceUrl": src_meta["sourceUrl"],
                            "uploadedBy": f"{user['name']} ({user['roleLabel']})",
                            "uploadedAt": datetime.now().strftime("%Y-%m-%d %I:%M %p"),
                            "extractedCount": len(b_rows),
                            "status": "Verified & Archived",
                            "linkedReports": [],
                        }
                        if sync_mode.startswith("🔄"):
                            st.session_state.depository = [d for d in st.session_state.depository if not (d["university"] == target_u and d["admissionBatch"] == b_lbl)]
                        st.session_state.depository.insert(0, new_dep_entry)

                    email_summaries = []
                    if auto_email_managers and selected_notify_depts:
                        for dept_key in selected_notify_depts:
                            dept_tasks = [x for x in preview_list if x["department"] == dept_key]
                            if not dept_tasks:
                                continue
                            _, mail_msg = send_sla_commitment_email_to_members(
                                recipients=get_dynamic_recipients_for_dept(dept_key),
                                department_name=dept_key,
                                university_name=target_u,
                                admin_name=user["name"],
                                task_rows=dept_tasks,
                                cc_recipients=get_dynamic_cc_for_dept(dept_key),
                            )
                            email_summaries.append(f"{dept_key}: {mail_msg}")

                    for b_lbl in batches_in_ext:
                        t_key = f"{target_u}||{b_lbl}"
                        if t_key in st.session_state.alliance_reminder_tracker:
                            st.session_state.alliance_reminder_tracker[t_key]["status"] = "✅ Calendar Uploaded (Reminders Stopped)"

                    alliance_recips = get_alliance_partners_for_uni(target_u)
                    if auto_email_managers and notify_alliance_on_sync and alliance_recips:
                        _, ap_msg = send_workflow_notification_email(
                            recipients=alliance_recips,
                            subject=f"[Schedule Updated] Academic Calendar Published for {target_u} ({', '.join(batches_in_ext)})",
                            headline=f"University Academic Calendar Synced — {target_u}",
                            body_intro=f"Associate Director <strong>{user['name']}</strong> has uploaded the academic calendar for <strong>{target_u}</strong> ({', '.join(batches_in_ext)}). 5-working-day reminders are now stopped.",
                            task_rows=preview_list[:8],
                            cta_note="Verify the extracted dates in the portal.",
                            cc_recipients=get_dynamic_cc_for_dept("ALLIANCE_PARTNER"),
                        )
                        email_summaries.append(f"Alliance Partner ({target_u}): {ap_msg}")

                    st.session_state["last_upload_email_summary"] = email_summaries
                    st.session_state.extracted_preview = []
                    st.session_state.active_stage_idx = 1
                    st.rerun()
                if c_s2.button("Discard", use_container_width=True):
                    st.session_state.extracted_preview = []
                    st.rerun()

            with st.expander("⏳ University Calendar Not Received Yet? Generate Provisional (YTBP) & Trigger Alliance Partner"):
                py_c1, py_c2, py_c3 = st.columns([1.6, 1.0, 1.0])
                prov_uni = py_c1.selectbox("University Awaiting Calendar", [u["name"] for u in st.session_state.universities], key="prov_ytbp_uni")
                prov_batch = py_c2.selectbox("Intake Batch", ["July 2026", "Jan 2027", "July 2027"], key="prov_ytbp_batch")
                prov_prog = py_c3.text_input("Primary Program", value="MBA", key="prov_ytbp_prog")
                if st.button("⚡ Generate Provisional YTBP & Email Alliance Partner", use_container_width=True):
                    prov_rows = generate_provisional_ytbp_schedule(prov_uni, prov_batch, prov_prog.strip() or "MBA")
                    st.session_state.activities = prov_rows + st.session_state.activities
                    for d_k in ["LMS Operations", "Online Session Dept", "Exam Department"]:
                        d_sub = [r for r in prov_rows if r["department"] == d_k]
                        send_sla_commitment_email_to_members(
                            recipients=get_dynamic_recipients_for_dept(d_k),
                            department_name=d_k,
                            university_name=prov_uni,
                            admin_name=user["name"],
                            task_rows=d_sub,
                            cc_recipients=get_dynamic_cc_for_dept(d_k),
                        )
                    _, ap_res_msg = send_alliance_partner_schedule_email(prov_uni, prov_batch, "Provisional YTBP Schedule Activated", user["name"])
                    st.success(f"Generated {len(prov_rows)} provisional YTBP milestones & triggered Alliance Partner 5-working-day cadence ({ap_res_msg})!")
                    st.rerun()


# ============================================================================
# STAGE 2 (idx=1): ACADEMIC CALENDAR INDEX & 5-WORKING-DAY REMINDER ENGINE
# ============================================================================
elif active_stage == 1:
    if st.session_state.get("last_upload_email_summary"):
        summary_lines = st.session_state.pop("last_upload_email_summary")
        st.success("✅ **Calendar Synced & Notifications Triggered:**\n\n" + "\n".join(f"- {s}" for s in summary_lines))
    st.subheader("Step 2 of 6: Academic Calendar Compliance Index & Alliance Partner Reminders")

    intake_options = ["All Intakes", "July 2026", "Jan 2027"]
    default_intake_idx = intake_options.index(sel_batch) if sel_batch in intake_options else 0
    intake_filter_tab = st.radio("Segregate Index by Intake Batch", intake_options, index=default_intake_idx, horizontal=True)
    effective_batch = sel_batch if sel_batch != "All" else intake_filter_tab

    today_str = date.today().isoformat()
    due_reminders = []
    for t_key, t_info in st.session_state.alliance_reminder_tracker.items():
        if t_info.get("status", "").startswith("✅"):
            continue
        uni_has_cal = any(d["university"] == t_info["university"] and (t_info["intakeBatch"] in d.get("admissionBatch", "") or t_info["intakeBatch"] == "All Intakes") for d in st.session_state.depository)
        if uni_has_cal:
            t_info["status"] = "✅ Calendar Uploaded (Reminders Stopped)"
            continue
        if t_info.get("nextReminderDate", today_str) <= today_str:
            due_reminders.append(t_info)

    with st.container(border=True):
        st.markdown("#### 🎯 University-Wise Selective Email & 5-Working-Day Reminder Dispatch")
        st.caption(
            f"**{len(due_reminders)} university intake(s)** due for a 5-working-day Alliance reminder today (`{today_str}`). "
            "Select specific university(ies) below to dispatch targeted Alliance Partner reminders or Department SLA commitment notices."
        )
        all_visible_unis = [
            u["name"]
            for u in st.session_state.universities
            if ("ALL" in allowed_unis or u["name"] in allowed_unis) and (sel_uni == "All" or u["name"] == sel_uni)
        ]
        due_uni_names = [d["university"] for d in due_reminders if d["university"] in all_visible_unis]

        sel_c1, sel_c2 = st.columns([1.8, 1.2])
        target_selective_unis = sel_c1.multiselect(
            "1️⃣ Select Target University(ies) for Email / Reminder",
            options=all_visible_unis,
            default=due_uni_names[:1] if due_uni_names else (all_visible_unis[:1] if all_visible_unis else []),
            key="step2_selective_unis",
        )
        all_dept_names = [d["name"] for d in st.session_state.office_departments]
        target_selective_depts = sel_c2.multiselect(
            "2️⃣ Select Department(s) (for SLA Commitment Reminder)",
            options=all_dept_names,
            default=all_dept_names,
            key="step2_selective_depts",
        )

        btn_c1, btn_c2, btn_c3 = st.columns([1.2, 1.3, 1.1])
        trk_batch_target = "July 2026" if effective_batch in ["All", "All Intakes"] else effective_batch

        if btn_c1.button(
            f"🤝 Send Alliance Reminder to Selected ({len(target_selective_unis)})",
            type="primary",
            disabled=(len(target_selective_unis) == 0),
            use_container_width=True,
        ):
            sent_logs = []
            for u_name in target_selective_unis:
                _, msg_ap = send_alliance_partner_schedule_email(
                    u_name,
                    trk_batch_target,
                    "Selective University-Wise 5-Working-Day Follow-Up Reminder",
                    user["name"],
                )
                sent_logs.append(f"**{u_name}**: {msg_ap}")
            st.success("✅ Dispatched University-Wise Alliance Partner Reminder(s):\n\n" + "\n".join(f"- {x}" for x in sent_logs))
            st.rerun()

        if btn_c2.button(
            f"📧 Send Selective Dept SLA Notice ({len(target_selective_unis)} Uni)",
            disabled=(len(target_selective_unis) == 0 or len(target_selective_depts) == 0),
            use_container_width=True,
        ):
            sla_logs = []
            for u_name in target_selective_unis:
                for d_name in target_selective_depts:
                    matching_tasks = [
                        a
                        for a in st.session_state.activities
                        if a["university"] == u_name
                        and a["department"] == d_name
                        and (effective_batch in ["All", "All Intakes"] or a["admissionBatch"] == effective_batch)
                        and a["status"] not in ["Completed", "Closed / Verified"]
                    ]
                    if not matching_tasks:
                        sla_logs.append(f"**{u_name} ({d_name})**: Skipped (no pending tasks)")
                        continue
                    _, msg_sla = send_sla_commitment_email_to_members(
                        recipients=get_dynamic_recipients_for_dept(d_name),
                        department_name=d_name,
                        university_name=u_name,
                        admin_name=user["name"],
                        task_rows=matching_tasks,
                        cc_recipients=get_dynamic_cc_for_dept(d_name),
                    )
                    sla_logs.append(f"**{u_name} ({d_name})**: {msg_sla}")
            st.success("✅ Selective University-Wise SLA Notices Processed:\n\n" + "\n".join(f"- {x}" for x in sla_logs))
            st.rerun()

        if btn_c3.button(
            f"🔔 Run All Due 5-Day Reminders ({len(due_reminders)})",
            disabled=(len(due_reminders) == 0),
            use_container_width=True,
        ):
            for d_item in due_reminders:
                send_alliance_partner_schedule_email(d_item["university"], d_item["intakeBatch"], "Automated 5-Working-Day Follow-Up Reminder", user["name"])
            st.success(f"Dispatched {len(due_reminders)} due Alliance Partner reminder(s) & scheduled next follow-up in 5 working days!")
            st.rerun()

    index_rows = []
    for u in st.session_state.universities:
        if "ALL" not in allowed_unis and u["name"] not in allowed_unis:
            continue
        if sel_uni != "All" and u["name"] != sel_uni:
            continue
        u_acts = [a for a in filtered_activities if a["university"] == u["name"] and (effective_batch in ["All", "All Intakes"] or a["admissionBatch"] == effective_batch)]
        u_deps = [d for d in st.session_state.depository if d["university"] == u["name"] and (effective_batch in ["All", "All Intakes"] or effective_batch in d["admissionBatch"])]
        closed_cnt = sum(1 for a in u_acts if a["status"] in ["Closed / Verified", "Completed"])
        cal_uploaded = len(u_deps) > 0
        ap_emails = get_alliance_partners_for_uni(u["name"])
        trk_batch = "July 2026" if effective_batch in ["All", "All Intakes"] else effective_batch
        trk_rec = st.session_state.alliance_reminder_tracker.get(f"{u['name']}||{trk_batch}", {})
        next_rem_lbl = "✅ Stopped (Uploaded)" if cal_uploaded else trk_rec.get("nextReminderDate", add_working_days(date.today(), 5).isoformat())

        index_rows.append(
            {
                "University": u["name"],
                "Short Code": u["shortName"],
                "Alliance Partner": ", ".join(ap_emails) if ap_emails else "Not Assigned",
                "Calendar Status": "✅ Uploaded" if cal_uploaded else "⏳ Pending Upload",
                "Next 5-Working-Day Reminder": next_rem_lbl,
                "Extracted Milestones": len(u_acts),
                "HOD Closed": f"{closed_cnt}/{len(u_acts)}",
            }
        )
    if index_rows:
        st.dataframe(pd.DataFrame(index_rows), use_container_width=True, hide_index=True)


# ============================================================================
# STAGE 3 (idx=2): SCHEDULE & INTERMEDIATE BRIDGE ACTIVITIES
# ============================================================================
elif active_stage == 2:
    st.subheader("Step 3 of 6: Master Schedule & Bridge Activities")
    if filtered_activities:
        edit_df = pd.DataFrame(
            [
                {
                    "ID": a["id"],
                    "University": a["university"],
                    "Batch": a["admissionBatch"],
                    "Program": a["program"],
                    "Sem": a["semester"],
                    "Department": a["department"],
                    "Milestone": a["title"],
                    "Schedule Window": a["displayDate"],
                    "Status": a["status"],
                    "Notes": a.get("notes", ""),
                }
                for a in filtered_activities
            ]
        )
        edited_df = st.data_editor(
            edit_df,
            use_container_width=True,
            hide_index=True,
            disabled=["ID", "University", "Batch", "Program", "Sem", "Department"],
            column_config={"Status": st.column_config.SelectboxColumn("Status", options=ALL_STATUS_OPTIONS, required=True)},
            key="schedule_inline_editor",
        )
        if st.button("💾 Save Inline Table Edits", type="primary"):
            updates_by_id = {r["ID"]: r for _, r in edited_df.iterrows()}
            for act in st.session_state.activities:
                if act["id"] in updates_by_id and can_user_edit_activity(act):
                    row_u = updates_by_id[act["id"]]
                    act["title"] = row_u["Milestone"]
                    act["displayDate"] = row_u["Schedule Window"]
                    act["status"] = row_u["Status"]
                    act["notes"] = row_u["Notes"]
            st.success("Saved inline updates!")
            st.rerun()


# ============================================================================
# STAGE 4 (idx=3): ROLE-LOCKED DEPARTMENT EXECUTION (LMS -> SESSION -> EXAM)
# ============================================================================
elif active_stage == 3:
    st.subheader("Step 4 of 6: Role-Locked Execution & Manager Deadline Commitment")
    office_depts = st.session_state.office_departments
    cols_dept = st.columns(max(1, len(office_depts)))
    for idx_d, dept_cfg in enumerate(office_depts):
        d_name = dept_cfg["name"]
        d_step_title = dept_cfg.get("stepTitle") or f"Stage {idx_d + 1}: {d_name}"
        owner_role_lbl = f"{dept_cfg.get('leadName', d_name)} ({dept_cfg.get('designation', 'Lead')})"
        with cols_dept[idx_d]:
            st.markdown(f"#### {d_step_title}")
            st.caption(f"👤 Lead: **{owner_role_lbl}**")
            d_acts = [a for a in filtered_activities if a["department"] == d_name]
            for act in d_acts:
                editable_by_me = can_user_edit_activity(act)
                with st.container(border=True):
                    st.markdown(f"**{act['title']}**")
                    st.caption(f"🏛️ {act['university']} • `{act['admissionBatch']}` • {act['semester']}")
                    st.caption(f"📅 Uni Window: **{act['displayDate']}** | Status: **{act['status']}**")
                    if act.get("managerDeadline"):
                        st.success(f"🗓️ **Manager Committed Deadline:** `{act['managerDeadline']}`")
                    else:
                        st.warning("⏳ **Manager Deadline:** Not yet committed")

                    if editable_by_me:
                        default_dt = date.today()
                        for dt_cand in [act.get("managerDeadline"), act.get("endDate")]:
                            if dt_cand:
                                try:
                                    default_dt = date.fromisoformat(dt_cand)
                                    break
                                except Exception:
                                    pass
                        picked_mgr_date = st.date_input("My Completion Deadline", value=default_dt, key=f"mgr_dt_{act['id']}")
                        mgr_note_input = st.text_input("Action Plan / Completion Remark", value=act.get("managerRemark", ""), key=f"mgr_rem_{act['id']}")
                        b_m1, b_m2 = st.columns(2)
                        if b_m1.button("📅 Commit Deadline & Notify Admin", key=f"commit_dt_{act['id']}", use_container_width=True):
                            act["managerDeadline"] = picked_mgr_date.isoformat()
                            act["managerRemark"] = mgr_note_input.strip()
                            if act["status"] in ["Planned", "YTBP", "NYP"]:
                                act["status"] = "In Progress"
                            send_workflow_notification_email(
                                recipients=get_dynamic_admin_recipients(),
                                subject=f"[Deadline Committed] {d_name} Updated Target Date for {act['university']}",
                                headline=f"{owner_role_lbl} Committed Completion Deadline",
                                body_intro=f"<strong>{user['name']}</strong> committed completion date <strong>{act['managerDeadline']}</strong>.",
                                task_rows=[act],
                                cta_note="Review updated manager deadline in the portal.",
                            )
                            st.success(f"Deadline `{act['managerDeadline']}` saved & Admin notified!")
                            st.rerun()
                        if act["status"] not in ["Completed", "Closed / Verified"]:
                            if b_m2.button("✅ Mark Completed & Notify Admin", key=f"dept_done_{act['id']}", type="primary", use_container_width=True):
                                act["status"] = "Completed"
                                act["completedBy"] = f"{user['name']} ({user['roleLabel']})"
                                act["completedAt"] = datetime.now().strftime("%Y-%m-%d %I:%M %p")
                                send_workflow_notification_email(
                                    recipients=get_dynamic_admin_recipients(),
                                    subject=f"[Task Completed] {act['title']} — {act['university']}",
                                    headline=f"Task Completed by {user['roleLabel']}",
                                    body_intro=f"<strong>{user['name']}</strong> marked task as <strong>Completed</strong>.",
                                    task_rows=[act],
                                    cta_note="Verify completion in Step 5.",
                                )
                                st.success("Marked Completed & Admin notified!")
                                st.rerun()
                    else:
                        st.caption(f"🔒 Locked: Only **{owner_role_lbl}** can update this task.")


# ============================================================================
# STAGE 5 (idx=4): HOD OUTCOME DATE EXTRACTION & SLA CLASSIFICATION
# ============================================================================
elif active_stage == 4:
    st.subheader("Step 5 of 6: HOD Outcome Date Extraction & SLA Classification")
    if filtered_activities:
        act_map = {f"[{a['admissionBatch']}] {a['university']} — {a['title']} ({a['status']})": a for a in filtered_activities}
        chosen_lbl = st.selectbox("Select Milestone to Record HOD Outcome", list(act_map.keys()))
        target_act = act_map[chosen_lbl]
        if can_user_edit_activity(target_act):
            with st.form("hod_outcome_form"):
                outcome_txt = st.text_input("HOD Outcome Declaration / Completion Date*", value=f"Completed / Result declared on {target_act['endDate']}")
                proof_url = st.text_input("Google Sheet / Conduction Proof URL", value="https://docs.google.com/spreadsheets/d/outcome-verification-log")
                if st.form_submit_button("🔍 Extract Outcome Date & Close Milestone", type="primary"):
                    parsed_res = parse_outcome_date_and_variance(outcome_txt, target_act["endDate"])
                    timeliness = parsed_res["timeliness"] if parsed_res else "On Time"
                    actual_dt_lbl = parsed_res["formattedDate"] if parsed_res else date.today().strftime("%d %b %Y")
                    var_lbl = parsed_res["varianceLabel"] if parsed_res else "Verified on target window"
                    target_act["status"] = "Delayed" if timeliness == "Delayed" else "Closed / Verified"
                    target_act["closureProof"] = {"outcomeStatement": outcome_txt, "sourceUrl": proof_url, "actualCompletionDate": actual_dt_lbl, "timeliness": timeliness, "varianceLabel": var_lbl, "verifiedBy": f"{user['name']} ({user['roleLabel']})"}
                    st.success(f"Extracted Date: **{actual_dt_lbl}** → Classified as **{timeliness}** ({var_lbl})!")
                    st.rerun()


# ============================================================================
# STAGE 6 (idx=5): CENTRAL DEPOSITORY & GOVERNANCE REPORT EXPORTS
# ============================================================================
elif active_stage == 5:
    st.subheader("Step 6 of 6: Central Depository & Governance Report Exports")
    export_df = pd.DataFrame(
        [
            {
                "University": a["university"],
                "Admission Batch": a["admissionBatch"],
                "Academic Session": a["academicSession"],
                "Program": a["program"],
                "Semester": a["semester"],
                "Department": a["department"],
                "Milestone": a["title"],
                "Schedule Window": a["displayDate"],
                "Status": a["status"],
                "HOD Actual Date": (a.get("closureProof") or {}).get("actualCompletionDate", "Pending"),
                "SLA Timeliness": (a.get("closureProof") or {}).get("timeliness", "Pending"),
            }
            for a in filtered_activities
        ]
    )
    exp_c1, exp_c2 = st.columns(2)
    exp_c1.download_button("📥 Download Master Schedule & SLA Report (CSV)", data=export_df.to_csv(index=False).encode("utf-8"), file_name=f"Academic_Command_Report_{date.today().isoformat()}.csv", mime="text/csv", type="primary", use_container_width=True)
    html_report = f"<html><body style='font-family:sans-serif;padding:24px;'><h2>Multi-University Academic Governance Report</h2>{export_df.to_html(index=False)}</body></html>"
    exp_c2.download_button("📄 Download Executive Audit Summary (HTML)", data=html_report.encode("utf-8"), file_name=f"Governance_Audit_{date.today().isoformat()}.html", mime="text/html", use_container_width=True)

    st.divider()
    st.markdown("#### 🗂️ Archived Academic Calendars in Central Depository")
    visible_depository = [
        d
        for d in st.session_state.depository
        if ("ALL" in allowed_unis or d["university"] in allowed_unis)
        and (sel_uni == "All" or d["university"] == sel_uni)
        and (sel_batch == "All" or sel_batch in d.get("admissionBatch", ""))
    ]

    if not visible_depository:
        st.info("No deposited academic calendars match the current University / Batch filter.")
    else:
        dep_table_df = pd.DataFrame(
            [
                {
                    "Vault ID": d["id"],
                    "University": d["university"],
                    "Admission Batch": d["admissionBatch"],
                    "Academic Session": d["academicSession"],
                    "Semester Scope": d["semester"],
                    "Source File": d["fileName"],
                    "Source Type": d["sourceType"],
                    "Milestones": d["extractedCount"],
                    "Uploaded By": d["uploadedBy"],
                    "Uploaded At": d["uploadedAt"],
                    "Status": d["status"],
                }
                for d in visible_depository
            ]
        )
        st.dataframe(dep_table_df, use_container_width=True, hide_index=True)

        # Admin-Only Calendar Deletion Controls
        if perms.get("can_upload_calendar", False):
            with st.expander("🗑️ Admin Action: Delete Deposited Academic Calendar", expanded=False):
                st.caption(
                    "Remove an erroneous, superseded, or expired academic calendar from the Central Depository. "
                    "You can also choose whether to purge its associated milestones from the Master Schedule."
                )
                dep_choice_map = {
                    f"{d['university']} | {d['admissionBatch']} ({d['semester']}) — {d['fileName']} [{d['id']}]": d
                    for d in visible_depository
                }
                chosen_dep_label = st.selectbox(
                    "Select Academic Calendar to Delete",
                    options=list(dep_choice_map.keys()),
                    key="admin_delete_cal_select",
                )
                target_dep = dep_choice_map[chosen_dep_label]

                del_c1, del_c2 = st.columns(2)
                purge_linked_milestones = del_c1.checkbox(
                    "Also delete associated milestones from Master Schedule",
                    value=True,
                    key="admin_delete_cal_purge_acts",
                )
                confirm_cal_delete = del_c2.checkbox(
                    f"Confirm permanent deletion of '{target_dep['fileName']}'",
                    value=False,
                    key="admin_delete_cal_confirm",
                )

                if st.button(
                    "🗑️ Delete Selected Academic Calendar",
                    type="primary",
                    disabled=not confirm_cal_delete,
                    key="admin_delete_cal_btn",
                ):
                    st.session_state.depository = [
                        d for d in st.session_state.depository if d["id"] != target_dep["id"]
                    ]
                    removed_act_count = 0
                    if purge_linked_milestones:
                        before_len = len(st.session_state.activities)
                        st.session_state.activities = [
                            a
                            for a in st.session_state.activities
                            if not (
                                a["university"] == target_dep["university"]
                                and a["admissionBatch"] in target_dep["admissionBatch"]
                            )
                        ]
                        removed_act_count = before_len - len(st.session_state.activities)

                    # Re-activate Alliance 5-working-day tracker if no calendar remains for this university/batch
                    remaining_for_uni = [
                        d
                        for d in st.session_state.depository
                        if d["university"] == target_dep["university"]
                        and target_dep["admissionBatch"] in d.get("admissionBatch", "")
                    ]
                    if not remaining_for_uni:
                        for t_key, t_info in st.session_state.alliance_reminder_tracker.items():
                            if t_info["university"] == target_dep["university"]:
                                t_info["status"] = "Awaiting Official Calendar Update"
                                t_info["nextReminderDate"] = date.today().isoformat()

                    st.success(
                        f"Deleted calendar '{target_dep['fileName']}' ({target_dep['university']}) from Central Depository"
                        + (f" and purged {removed_act_count} linked milestone(s)." if purge_linked_milestones else ".")
                    )
                    st.rerun()
        else:
            st.caption("🔒 Read-Only Vault: Only Associate Directors / Admin Portal Managers can delete deposited calendars.")


# ============================================================================
# STAGE 7 (idx=6): USER CREDENTIALS, REPORTING MANAGER CC & ALLIANCE PARTNERS
# ============================================================================
elif active_stage == 6:
    st.subheader("🔐 Office Setup, Custom Departments, CC Bank (2–5 Rules) & User Rights")
    if not perms["can_manage_users"]:
        st.warning(f"🔒 Only **Associate Directors / Admin Portal Managers** can modify Office Setup or notification rules.")
    else:
        st.markdown("#### 🏢 v4.0 Office Setup: Custom Departments, Leads & Reporting Manager CC (2–5 CCs)")
        cc_bank_emails = [c["email"] for c in st.session_state.master_cc_bank]

        for d_idx, dept_item in enumerate(st.session_state.office_departments):
            with st.container(border=True):
                oc1, oc2, oc3, oc4 = st.columns([1.2, 1.1, 1.1, 1.3])
                new_d_name = oc1.text_input("Department Name", value=dept_item["name"], key=f"off_dname_{d_idx}")
                new_lead = oc2.text_input("Department Lead", value=dept_item.get("leadName", ""), key=f"off_lead_{d_idx}")
                new_desig = oc3.text_input("Designation", value=dept_item.get("designation", ""), key=f"off_desig_{d_idx}")
                new_email = oc4.text_input("Primary Email (To)", value=dept_item.get("email", ""), key=f"off_email_{d_idx}")

                existing_ccs = [e for e in dept_item.get("ccEmails", []) if e in cc_bank_emails]
                picked_ccs = st.multiselect(
                    f"Reporting Manager CC List for {new_d_name} (Select 2 to 5 CCs)",
                    options=cc_bank_emails,
                    default=existing_ccs,
                    key=f"off_ccs_{d_idx}",
                )
                if len(picked_ccs) < 2 or len(picked_ccs) > 5:
                    st.caption("⚠️ Governance Rule: Select between **2 and 5** CC recipients per department.")

                if st.button(f"💾 Save {new_d_name} Matrix & Sync CC Rules", key=f"save_off_dept_{d_idx}", type="primary"):
                    if len(picked_ccs) < 2 or len(picked_ccs) > 5:
                        st.error("Please select between 2 and 5 CC recipients before saving.")
                    else:
                        dept_item["name"] = new_d_name.strip()
                        dept_item["leadName"] = new_lead.strip()
                        dept_item["designation"] = new_desig.strip()
                        dept_item["email"] = new_email.strip().lower()
                        dept_item["ccEmails"] = picked_ccs
                        st.session_state.notification_rules[dept_item["name"]] = [dept_item["email"]]
                        st.session_state.notification_cc_rules[dept_item["name"]] = list(picked_ccs)
                        st.success(f"Saved {dept_item['name']} ({dept_item['leadName']} — {dept_item['designation']}) with {len(picked_ccs)} CC rules!")
                        st.rerun()

        with st.expander("➕ Add New Custom Department or Manage Master CC Bank"):
            with st.form("add_custom_dept_form"):
                ad1, ad2, ad3, ad4 = st.columns(4)
                c_dname = ad1.text_input("New Department Name", placeholder="e.g., Student Support Desk")
                c_lead = ad2.text_input("Lead Name", placeholder="e.g., Rahul Verma")
                c_desig = ad3.text_input("Designation", placeholder="e.g., Senior Manager")
                c_email = ad4.text_input("Primary Email", placeholder="support.lead@university-ops.edu.in")
                c_ccs = st.multiselect("Select 2–5 CC Recipients from Master CC Bank", options=cc_bank_emails, default=cc_bank_emails[:2])
                if st.form_submit_button("Add Custom Department", type="primary"):
                    if c_dname.strip() and 2 <= len(c_ccs) <= 5:
                        st.session_state.office_departments.append(
                            {
                                "name": c_dname.strip(),
                                "stepTitle": f"Stage {len(st.session_state.office_departments) + 1}: {c_dname.strip()}",
                                "leadName": c_lead.strip() or "Department Lead",
                                "designation": c_desig.strip() or "Manager",
                                "email": c_email.strip().lower(),
                                "ccEmails": c_ccs,
                            }
                        )
                        st.session_state.notification_rules[c_dname.strip()] = [c_email.strip().lower()]
                        st.session_state.notification_cc_rules[c_dname.strip()] = list(c_ccs)
                        st.success(f"Added custom department '{c_dname.strip()}'!")
                        st.rerun()
                    else:
                        st.error("Provide a department name and select 2 to 5 CC recipients.")

            with st.form("add_cc_bank_form"):
                cb1, cb2, cb3 = st.columns(3)
                cc_n = cb1.text_input("CC Contact Name", placeholder="e.g., Priya Menon")
                cc_d = cb2.text_input("Designation", placeholder="e.g., Deputy Director")
                cc_e = cb3.text_input("Email ID", placeholder="priya.menon@university-ops.edu.in")
                if st.form_submit_button("Add Contact to Master CC Bank"):
                    if cc_e.strip() and "@" in cc_e:
                        st.session_state.master_cc_bank.append(
                            {
                                "id": f"cc-{int(datetime.now().timestamp())}",
                                "name": cc_n.strip() or cc_e.split("@")[0],
                                "designation": cc_d.strip() or "Manager",
                                "email": cc_e.strip().lower(),
                            }
                        )
                        st.success(f"Added {cc_e.strip().lower()} to Master CC Bank!")
                        st.rerun()

        st.divider()
        st.markdown("#### 👥 Authorized Portal Users Directory")
        st.dataframe(pd.DataFrame([{"Name": u["name"], "Email": u["email"], "Role": ROLE_PERMISSIONS[u["role"]]["label"], "Active": u.get("active", True)} for u in st.session_state.authorized_users]), use_container_width=True, hide_index=True)

        st.markdown("#### 📬 Dynamic Notification Recipient Rules (Primary & Reporting Manager CC)")
        with st.form("dynamic_notification_rules_form"):
            nr1, nr2 = st.columns(2)
            lms_emails_str = nr1.text_input("LMS Operations Primary Recipients (To)", value=", ".join(st.session_state.notification_rules.get("LMS Operations", [])))
            lms_cc_str = nr2.text_input("LMS Reporting Manager CC", value=", ".join(st.session_state.notification_cc_rules.get("LMS Operations", [])))

            nr3, nr4 = st.columns(2)
            sess_emails_str = nr3.text_input("Online Session Dept Primary Recipients (To)", value=", ".join(st.session_state.notification_rules.get("Online Session Dept", [])))
            sess_cc_str = nr4.text_input("Online Session Reporting Manager CC", value=", ".join(st.session_state.notification_cc_rules.get("Online Session Dept", [])))

            nr5, nr6 = st.columns(2)
            exam_emails_str = nr5.text_input("Exam Department Primary Recipients (To)", value=", ".join(st.session_state.notification_rules.get("Exam Department", [])))
            exam_cc_str = nr6.text_input("Exam Department Reporting Manager CC", value=", ".join(st.session_state.notification_cc_rules.get("Exam Department", [])))

            nr7, nr8 = st.columns(2)
            admin_emails_str = nr7.text_input("Admin Escalation & Completion Alert Recipients (To)", value=", ".join(st.session_state.notification_rules.get("ADMIN_UPDATES", [])))
            ap_cc_str = nr8.text_input("Alliance Partner Reporting Manager CC", value=", ".join(st.session_state.notification_cc_rules.get("ALLIANCE_PARTNER", [])))

            if st.form_submit_button("💾 Save Primary & Reporting Manager CC Rules", type="primary"):
                def _split_emails(raw_s):
                    return [e.strip().lower() for e in raw_s.split(",") if e.strip()]
                st.session_state.notification_rules["LMS Operations"] = _split_emails(lms_emails_str)
                st.session_state.notification_rules["Online Session Dept"] = _split_emails(sess_emails_str)
                st.session_state.notification_rules["Exam Department"] = _split_emails(exam_emails_str)
                st.session_state.notification_rules["ADMIN_UPDATES"] = _split_emails(admin_emails_str)
                st.session_state.notification_cc_rules["LMS Operations"] = _split_emails(lms_cc_str)
                st.session_state.notification_cc_rules["Online Session Dept"] = _split_emails(sess_cc_str)
                st.session_state.notification_cc_rules["Exam Department"] = _split_emails(exam_cc_str)
                st.session_state.notification_cc_rules["ALLIANCE_PARTNER"] = _split_emails(ap_cc_str)
                st.success("Primary recipients and Reporting Manager CC rules updated!")
                st.rerun()

        if st.session_state.email_dispatch_logs:
            with st.expander(f"📨 Workflow Email Dispatch Audit Log ({len(st.session_state.email_dispatch_logs)})", expanded=True):
                st.dataframe(pd.DataFrame(st.session_state.email_dispatch_logs), use_container_width=True, hide_index=True)