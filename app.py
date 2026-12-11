"""
Multi-University Academic Command & Depository Portal (Streamlit Python Edition)
---------------------------------------------------------------------------------
Features:
1. Institutional SSO & 6-Digit OTP Login Gateway with Role-Based Access Control (RBAC):
   - Admin Portal Manager, LMS Manager, Online Session Manager, Exam Manager, Academic Auditor
2. Interactive Visual Process Stepper & Role-Guided Next-Action Prompts
3. Sequential Operational Workflow:
   - Step 1: Calendar Upload & Auto-Extraction (Local PDF/DOCX/CSV/TXT or Google Drive Link + Inline New University Onboarding + Auto Program Extraction)
   - Step 2: Academic Calendar Compliance Index & Multi-University Command Center (with 1-click drill-down)
   - Step 3: Interactive Schedule & Intermediate Bridge Activities (Inline Table Editing, Quick Filter Pills, YTBP & NYP statuses)
   - Step 4: Sequential Department Execution Workboards (LMS Operations -> Online Session Dept -> Exam Department with interactive sub-tasks)
   - Step 5: HOD Outcome Date Extraction (In Advance / On Time / Delayed) & Semester Session Closure
   - Step 6: Central Depository & Linked Activity Reports Vault (CSV & HTML Governance Report Exports)
   - Step 7: User Credentials & Access Rights Administration + Streamlit Secrets Generator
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
    page_title="Multi-University Academic Command & Depository",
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
            background: linear-gradient(180deg, #0f172a 0%, #1e1b4b 100%);
            border-right: 1px solid #1e293b;
        }
        section[data-testid="stSidebar"] * {
            color: #f1f5f9 !important;
        }
        section[data-testid="stSidebar"] .stButton button {
            background-color: rgba(255, 255, 255, 0.08) !important;
            border: 1px solid rgba(255, 255, 255, 0.16) !important;
            color: #ffffff !important;
            border-radius: 10px !important;
        }
        section[data-testid="stSidebar"] .stButton button:hover {
            background-color: rgba(239, 68, 68, 0.25) !important;
            border-color: #f87171 !important;
        }
        .main-header {
            background: linear-gradient(135deg, #0f172a 0%, #1e1b4b 55%, #312e81 100%);
            color: #ffffff !important;
            padding: 1.35rem 1.75rem;
            border-radius: 16px;
            margin-bottom: 1rem;
            box-shadow: 0 10px 25px -5px rgba(15, 23, 42, 0.25);
            border: 1px solid rgba(255, 255, 255, 0.12);
        }
        .main-header h2 {
            margin: 0;
            font-size: 1.45rem;
            font-weight: 800;
            letter-spacing: -0.02em;
            color: #ffffff !important;
        }
        .main-header p, .main-header strong {
            margin: 0.35rem 0 0 0;
            font-size: 0.85rem;
            color: #e2e8f0 !important;
        }
        div[data-testid="stMetric"] {
            background-color: var(--secondary-background-color) !important;
            border: 1px solid rgba(128, 128, 128, 0.25) !important;
            border-top: 3px solid #6366f1 !important;
            border-radius: 14px;
            padding: 0.85rem 1rem;
            box-shadow: 0 2px 6px rgba(15, 23, 42, 0.08);
        }
        div[data-testid="stMetricLabel"] p,
        div[data-testid="stMetricLabel"] label {
            color: var(--text-color) !important;
            opacity: 0.82;
        }
        div[data-testid="stMetricValue"] {
            font-weight: 800 !important;
            color: var(--text-color) !important;
        }
        .stButton > button {
            border-radius: 10px !important;
            font-weight: 600 !important;
            transition: all 0.15s ease-in-out;
        }
        /* Keep all widget labels on a single horizontal baseline so adjacent inputs align evenly */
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
        "label": "Admin Portal Manager",
        "can_upload_calendar": True,
        "can_add_university": True,
        "can_edit_all_depts": True,
        "can_approve_reports": True,
        "can_manage_users": True,
        "allowed_departments": ["Admin Portal", "LMS Operations", "Online Session Dept", "Exam Department"],
        "description": "Full access across all universities, calendar ingestion, onboarding & all departments.",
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
# HELPER FUNCTIONS: PARSING, EXTRACTION, GOOGLE DRIVE/SHEET FETCH & AUTH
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

def _extract_from_bytes_and_name(name: str, raw_bytes: bytes) -> str:
    """Internal universal extractor supporting PDF, DOCX, XLSX/XLS, CSV, TXT, Images (OCR), and ZIP."""
    lower_name = (name or "").lower()

    # 1. Multi-page PDF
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

    # 2. Word Document (.docx)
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

    # 3. Excel Workbooks (.xlsx / .xls) — reads all sheets cleanly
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

    # 4. CSV Files (.csv)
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

    # 5. Images (.jpg, .jpeg, .png, .webp, .bmp, .tif, .tiff) — supports multi-frame TIFF + OCR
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
        return f"Image Calendar File: {name} (Install Tesseract OCR or paste key rows below if scanned image)"

    # 6. ZIP Archives containing multiple calendar files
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

    # 7. Plain Text / Markdown / RTF / Legacy DOC fallback
    try:
        decoded = raw_bytes.decode("utf-8", errors="ignore")
        # Strip binary noise if legacy .doc
        cleaned = re.sub(r"[^\x09\x0A\x0D\x20-\x7E]", " ", decoded)
        cleaned = re.sub(r" {3,}", "\n", cleaned)
        return cleaned.strip() or f"File: {name}"
    except Exception:
        return f"File: {name}"


def extract_text_from_uploaded_file(uploaded_file) -> str:
    """Extracts readable text from multi-page PDF, DOCX, Excel, CSV, TXT, Images (JPG/PNG/TIFF), or ZIP."""
    if uploaded_file is None:
        return ""
    raw_bytes = uploaded_file.read()
    uploaded_file.seek(0)
    return _extract_from_bytes_and_name(uploaded_file.name, raw_bytes)


def extract_programs_from_text(text_input: str) -> list:
    """Scans academic calendar text for any offered degree programs mentioned in the document."""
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


def run_calendar_extraction(text_input: str, meta: dict, source_label: str) -> list:
    """Parses calendar lines into structured milestones and auto-detects university & mentioned programs."""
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
            if uni_title_match:
                detected_uni = uni_title_match.group(1).strip()
            else:
                detected_uni = "Unassigned University (Select from Dropdown)"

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
    multi_prog_note = (
        f" | Detected Programs: {', '.join(target_programs)}" if len(target_programs) > 1 else ""
    )

    # Detect intake batch context per line (e.g., July 2026 vs Jan 2027) so multi-batch calendars auto-segregate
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
        # Match headings like "SEMESTER-I", "SEMESTER-l", "SEMESTER - IV", "Semester 2", "Sem-III"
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
        m_batch = re.search(
            r"\b(Jan(?:uary)?|Jul(?:y)?)\s*[-/]?\s*(202\d)\b",
            txt,
            re.IGNORECASE,
        )
        if m_batch:
            mon_raw = m_batch.group(1).lower()
            yr = int(m_batch.group(2))
            norm_mon = "Jan" if mon_raw.startswith("jan") else "July"
            b_label = f"{norm_mon} {yr}"
            return b_label, compute_session_for_batch_and_sem(b_label, current_sem)
        return current_batch, compute_session_for_batch_and_sem(current_batch, current_sem)

    rules = [
        {
            "keywords": ["orientation", "induction", "commencement of semester", "commencement of first", "commencement of second", "start session", "lms access"],
            "department": "LMS Operations",
            "category": "Orientation & Onboarding",
            "defaultStart": "2026-10-17",
            "defaultEnd": "2026-10-20",
        },
        {
            "keywords": ["live", "pcp", "academic classes", "discussion forum", "webinar"],
            "department": "Online Session Dept",
            "category": "Live Online Sessions / PCP",
            "defaultStart": "2026-10-23",
            "defaultEnd": "2027-01-31",
        },
        {
            "keywords": ["assignment", "cia", "internal", "continuous assessment"],
            "department": "LMS Operations",
            "category": "Internal Marks / CIA / Assignments",
            "defaultStart": "2026-12-15",
            "defaultEnd": "2027-02-14",
        },
        {
            "keywords": ["mock", "preparatory", "notification", "hall ticket"],
            "department": "Exam Department",
            "category": "Mock Tests & Exam Prep",
            "defaultStart": "2027-02-17",
            "defaultEnd": "2027-02-27",
        },
        {
            "keywords": ["term end", "end online exam", "semester end", "online examination"],
            "department": "Exam Department",
            "category": "Term-End Examinations",
            "defaultStart": "2027-03-03",
            "defaultEnd": "2027-03-18",
        },
        {
            "keywords": ["result", "declaration", "fee payment", "next semester"],
            "department": "Exam Department",
            "category": "Results & Progression",
            "defaultStart": "2027-04-20",
            "defaultEnd": "2027-04-25",
        },
    ]

    date_token_regex = re.compile(
        r"(\d{1,2}(?:st|nd|rd|th)?\s+[A-Za-z]+\s+\d{4}(?:\s*[-–to]+\s*\d{1,2}(?:st|nd|rd|th)?\s+[A-Za-z]+\s+\d{4})?|[A-Za-z]+\s+\d{4}(?:\s+to\s+[A-Za-z]+\s+\d{4})?|Before\s+\d{1,2}(?:st|nd|rd|th)?\s+[A-Za-z]+\s+\d{4})",
        re.IGNORECASE,
    )

    # Split into page blocks if PDF page markers exist so each page's semester & dates are parsed cleanly
    raw_pages = re.split(r"===\s*PAGE\s+\d+\s*===", text_input or "")
    pages_to_process = [p.strip() for p in raw_pages if p.strip()] or [text_input or ""]

    parsed = []
    ts = int(datetime.now().timestamp())
    active_batch_ctx = default_batch
    active_sem_ctx = default_sem

    for p_idx, page_body in enumerate(pages_to_process):
        # 1. Determine page-level semester header first (e.g., SEMESTER-I, SEMESTER-II, SEMESTER-III, SEMESTER - IV)
        header_lines = page_body.splitlines()[:14]
        for h_line in header_lines:
            if "semester" in h_line.lower() or re.search(r"\bsem\s*[-–:]?\s*(vi|iv|v|iii|lll|ii|ll|i|l|[1-6])\b", h_line, re.IGNORECASE):
                if "commencement of" not in h_line.lower() or "tentative" not in h_line.lower():
                    active_sem_ctx = detect_line_semester(h_line, active_sem_ctx)
            if any(tag in h_line.lower() for tag in ["batch", "intake", "admission", "cycle", "session"]):
                active_batch_ctx, _ = detect_line_batch_and_session(h_line, active_batch_ctx, active_sem_ctx)

        page_lines = [l.strip() for l in page_body.splitlines() if len(l.strip()) > 3]
        # Collect standalone dates on the page as fallback for multi-column PDF tables where dates appear below event titles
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

            # Check if a single PDF line merged multiple events (common in pypdf table cells)
            # Split merged cell lines at known milestone starts while keeping short lines intact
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
                        # Check immediate next line if pypdf put the date on the following line
                        next_line_dates = date_token_regex.findall(page_lines[l_idx + 1])
                        if next_line_dates and not any(
                            kw in page_lines[l_idx + 1].lower() for r in rules for kw in r["keywords"]
                        ):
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
                            "endDate": matched_rule["defaultEnd"],
                            "displayDate": extracted_date_str,
                            "status": "Planned",
                            "owner": f"{matched_rule['department']} Manager",
                            "notes": f"Auto-extracted via {source_label} (Page {p_idx + 1}){multi_prog_note}",
                            "deptPlans": [],
                            "closureProof": None,
                        }
                    )

        # Fallback if a page had a valid semester header (e.g., Page 2/3/4) but unusual table formatting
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
            {
                **base_fields,
                "id": f"ext-{ts}-1",
                "department": "LMS Operations",
                "category": "Orientation & Onboarding",
                "title": "Batch Induction & LMS Self-Learning Portal Activation",
                "startDate": "2026-08-01",
                "endDate": "2026-08-10",
                "displayDate": "01 Aug 2026 – 10 Aug 2026",
                "status": "Planned",
                "owner": "LMS Manager",
                "notes": f"Extracted from {source_label}{multi_prog_note}",
            },
            {
                **base_fields,
                "id": f"ext-{ts}-2",
                "department": "Online Session Dept",
                "category": "Live Online Sessions / PCP",
                "title": "Live Online Academic Sessions & Discussion Forums",
                "startDate": "2026-08-15",
                "endDate": "2026-11-20",
                "displayDate": "15 Aug 2026 – 20 Nov 2026",
                "status": "Planned",
                "owner": "Online Session Manager",
                "notes": f"Extracted from {source_label}{multi_prog_note}",
            },
            {
                **base_fields,
                "id": f"ext-{ts}-3",
                "department": "Exam Department",
                "category": "Internal Marks / CIA / Assignments",
                "title": "Continuous Internal Evaluation (CIA) Marks Submission",
                "startDate": "2026-11-01",
                "endDate": "2026-11-25",
                "displayDate": "Before 25 Nov 2026",
                "status": "Action Required",
                "owner": "Exam Manager",
                "notes": f"Extracted from {source_label}{multi_prog_note}",
            },
            {
                **base_fields,
                "id": f"ext-{ts}-4",
                "department": "Exam Department",
                "category": "Term-End Examinations",
                "title": "Semester Term-End Online Examinations & Result Declaration",
                "startDate": "2026-12-05",
                "endDate": "2026-12-22",
                "displayDate": "05 Dec 2026 – 22 Dec 2026",
                "status": "Planned",
                "owner": "Exam Manager",
                "notes": f"Extracted from {source_label}{multi_prog_note}",
            },
        ]

    return parsed


def get_initial_users():
    """
    Loads authorized users from Streamlit Secrets ([authorized_users] & APPROVED_EMAILS)
    if configured, merged with default fallback directory.
    """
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
                if isinstance(unis_raw, str):
                    unis_list = [u.strip() for u in unis_raw.split(",") if u.strip()] or ["ALL"]
                else:
                    unis_list = list(unis_raw) if unis_raw else ["ALL"]
                secret_users.append(
                    {
                        "id": f"sec-usr-{idx + 1}",
                        "name": str(item.get("name", email_val.split("@")[0].title())),
                        "email": email_val,
                        "mobile": str(item.get("mobile", "")).strip(),
                        "role": role_val,
                        "allowed_universities": unis_list,
                        "sso_enabled": bool(item.get("sso_enabled", True)),
                        "active": bool(item.get("active", True)),
                        "source": "Streamlit Secrets",
                    }
                )

        # Also include any emails listed under APPROVED_EMAILS if not already added
        approved_list = st.secrets.get("APPROVED_EMAILS", None) or st.secrets.get("approved_emails", None)
        if approved_list:
            for idx, raw_em in enumerate(approved_list):
                em = str(raw_em).strip().lower()
                if em and em not in seen_emails:
                    seen_emails.add(em)
                    secret_users.append(
                        {
                            "id": f"app-usr-{idx + 1}",
                            "name": em.split("@")[0].replace(".", " ").title(),
                            "email": em,
                            "mobile": "",
                            "role": "ADMIN_PORTAL_MANAGER",
                            "allowed_universities": ["ALL"],
                            "sso_enabled": True,
                            "active": True,
                            "source": "APPROVED_EMAILS",
                        }
                    )
    except Exception:
        secret_users = []

    if secret_users:
        return secret_users

    return [
        {
            "id": "usr-1",
            "name": "Dr. R. K. Sharma",
            "email": "admin@university-ops.edu.in",
            "mobile": "+919820010001",
            "role": "ADMIN_PORTAL_MANAGER",
            "allowed_universities": ["ALL"],
            "sso_enabled": True,
            "active": True,
            "source": "Default Directory",
        },
        {
            "id": "usr-2",
            "name": "Sneha Deshmukh",
            "email": "lms.manager@university-ops.edu.in",
            "mobile": "+919820010002",
            "role": "LMS_MANAGER",
            "allowed_universities": ["ALL"],
            "sso_enabled": True,
            "active": True,
            "source": "Default Directory",
        },
        {
            "id": "usr-3",
            "name": "Anand Kulkarni",
            "email": "session.manager@university-ops.edu.in",
            "mobile": "+919820010003",
            "role": "SESSION_MANAGER",
            "allowed_universities": ["ALL"],
            "sso_enabled": True,
            "active": True,
            "source": "Default Directory",
        },
        {
            "id": "usr-4",
            "name": "Prof. Meera Nair",
            "email": "exam.manager@university-ops.edu.in",
            "mobile": "+919820010004",
            "role": "EXAM_MANAGER",
            "allowed_universities": ["ALL"],
            "sso_enabled": True,
            "active": True,
            "source": "Default Directory",
        },
        {
            "id": "usr-5",
            "name": "Vikramjit Rao",
            "email": "auditor@university-ops.edu.in",
            "mobile": "+919820010005",
            "role": "AUDITOR",
            "allowed_universities": ["ALL"],
            "sso_enabled": True,
            "active": True,
            "source": "Default Directory",
        },
    ]


def find_authorized_user(identifier: str):
    """Finds an active user record matching an email address or normalized mobile number."""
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
    """Attempts to read publicly shared Google Sheets, Google Docs, or Drive files."""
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
    """Reads SMTP settings from [smtp], SMTP_HOST/SMTP_USER/SMTP_PASS, or lowercase keys safely."""
    try:
        if not hasattr(st, "secrets"):
            return None
        cfg = st.secrets.get("smtp", None)
        if cfg is None:
            host_val = st.secrets.get("SMTP_HOST") or st.secrets.get("smtp_host")
            user_val = st.secrets.get("SMTP_USER") or st.secrets.get("smtp_username") or st.secrets.get("smtp_user")
            pass_val = st.secrets.get("SMTP_PASS") or st.secrets.get("smtp_password") or st.secrets.get("smtp_pass")
            port_val = st.secrets.get("SMTP_PORT") or st.secrets.get("smtp_port") or 587
            from_val = (
                st.secrets.get("SMTP_FROM")
                or st.secrets.get("smtp_from_email")
                or user_val
            )
            if host_val or user_val or pass_val:
                cfg = {
                    "host": host_val,
                    "port": port_val,
                    "username": user_val,
                    "password": pass_val,
                    "from_email": from_val,
                }
        if not cfg:
            return None
        host = str(cfg.get("host", "")).strip()
        username = str(cfg.get("username", "")).strip()
        # Strip spaces automatically in case a 16-char Google App Password was pasted with spaces
        password = str(cfg.get("password", "")).replace(" ", "").strip()
        port = int(cfg.get("port", 587))
        from_email = str(cfg.get("from_email", username)).strip() or username
        if host and username and password:
            return {
                "host": host,
                "port": port,
                "username": username,
                "password": password,
                "from_email": from_email,
            }
    except Exception:
        return None
    return None


def dispatch_otp_code(user_record: dict, otp_code: str):
    """Sends a real 6-digit HTML + plain-text OTP email using configured SMTP credentials."""
    smtp_cfg = get_smtp_configuration()
    if not smtp_cfg:
        return (
            False,
            "SMTP not configured yet — add `[smtp]` in Streamlit Cloud Settings → Secrets to send real emails.",
        )

    try:
        role_title = ROLE_PERMISSIONS[user_record["role"]]["label"]
        msg = EmailMessage()
        msg["Subject"] = f"{otp_code} is your Academic Command Portal Verification Code"
        msg["From"] = f"Academic Command Portal <{smtp_cfg['from_email']}>"
        msg["To"] = user_record["email"]
        msg.set_content(
            f"Hello {user_record['name']},\n\n"
            f"Your 6-digit one-time verification code (OTP) to access the Multi-University Academic Command Portal "
            f"as {role_title} is:\n\n"
            f"    {otp_code}\n\n"
            f"This code expires in 5 minutes. If you did not request this login, please ignore this email.\n"
        )
        msg.add_alternative(
            f"""
            <div style="font-family:'Segoe UI',Arial,sans-serif;max-width:480px;margin:auto;padding:24px;border:1px solid #e2e8f0;border-radius:14px;background:#ffffff;">
                <h2 style="margin:0 0 8px 0;color:#1e1b4b;font-size:18px;">Multi-University Academic Command</h2>
                <p style="margin:0 0 16px 0;color:#475569;font-size:13px;">Hello <strong>{user_record['name']}</strong> ({role_title}),</p>
                <p style="margin:0 0 12px 0;color:#334155;font-size:13px;">Use the verification code below to complete your sign-in:</p>
                <div style="background:#eef2ff;border:1px dashed #6366f1;border-radius:10px;padding:14px;text-align:center;font-size:28px;font-weight:800;letter-spacing:8px;color:#312e81;margin:16px 0;">
                    {otp_code}
                </div>
                <p style="margin:12px 0 0 0;color:#64748b;font-size:11px;">Valid for 5 minutes • Credential-Verified Operations Access</p>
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

        return True, f"Live 6-digit OTP email sent to {user_record['email']} via {smtp_cfg['host']}"
    except smtplib.SMTPAuthenticationError:
        return (
            False,
            "SMTP Authentication Failed: If using Gmail, generate a 16-character Google App Password (with 2-Step Verification enabled) and paste it in `[smtp] password`.",
        )
    except Exception as exc:
        return False, f"SMTP Delivery Error: {exc}"


def get_dynamic_recipients_for_dept(department_name: str, extra_emails: list = None) -> list:
    """Resolves dynamic notification recipients configured by Admin for a given department or event."""
    rules = st.session_state.get("notification_rules", {})
    configured = list(rules.get(department_name, []))
    # Also match active users whose role maps to this department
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
    """Resolves dynamic Reporting Manager CC email IDs configured by Admin for a given department or event."""
    cc_rules = st.session_state.get("notification_cc_rules", {})
    return sorted(list({e.strip().lower() for e in cc_rules.get(department_name, []) if e and "@" in e}))


def get_dynamic_admin_recipients() -> list:
    """Resolves dynamic Admin recipients notified whenever a manager commits a deadline or completes a task."""
    rules = st.session_state.get("notification_rules", {})
    admins = list(rules.get("ADMIN_UPDATES", []))
    for u in st.session_state.authorized_users:
        if u.get("active", True) and u["role"] == "ADMIN_PORTAL_MANAGER":
            if u["email"] not in admins:
                admins.append(u["email"])
    return admins


def resolve_member_name_for_email(email_addr: str, fallback_dept: str = "Team Member") -> str:
    """Resolves the registered team member's full name from their email ID."""
    clean_em = (email_addr or "").strip().lower()
    for u in st.session_state.authorized_users:
        if u["email"].strip().lower() == clean_em:
            return u["name"]
    if "@" in clean_em:
        return clean_em.split("@")[0].replace(".", " ").replace("_", " ").title()
    return f"{fallback_dept} Lead"


def compute_suggested_internal_date(end_date_str: str) -> str:
    """Computes a recommended internal SLA target date (5 days prior to the official university end date)."""
    try:
        dt = date.fromisoformat((end_date_str or "").strip())
        internal_dt = dt - timedelta(days=5)
        return internal_dt.strftime("%d %b %Y")
    except Exception:
        return "5 Days Prior to Official Deadline"


def add_working_days(start_dt: date, working_days: int = 5) -> date:
    """Adds N working days (Mon–Fri, skipping Saturday & Sunday) to a given date."""
    curr = start_dt
    added = 0
    while added < working_days:
        curr += timedelta(days=1)
        if curr.weekday() < 5:  # 0=Mon ... 4=Fri
            added += 1
    return curr


def get_alliance_partners_for_uni(university_name: str) -> list:
    """Resolves assigned University Alliance Partner email IDs for a specific university."""
    ap_map = st.session_state.get("alliance_partners", {})
    uni_specific = [e.strip().lower() for e in ap_map.get(university_name, []) if e and "@" in e]
    if uni_specific:
        return sorted(list(set(uni_specific)))
    default_ap = [e.strip().lower() for e in ap_map.get("DEFAULT_ALLIANCE", []) if e and "@" in e]
    return sorted(list(set(default_ap)))


def send_alliance_partner_schedule_email(
    university_name: str,
    intake_batch: str,
    trigger_reason: str,
    admin_name: str,
):
    """
    Sends an email to the assigned University Alliance Partner(s) requesting/confirming
    the official university academic calendar schedule and logs a 5-working-day follow-up tracker.
    """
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

    subject = (
        f"[Action Required | Follow-Up #{reminder_num}] Official Academic Calendar & Schedule Update – "
        f"{university_name} ({intake_batch})"
    )
    headline = f"University Alliance Schedule Coordination ({university_name})"
    body_intro = (
        f"Dear Alliance Partner,<br/><br/>"
        f"<strong>Trigger:</strong> {trigger_reason} (Initiated by <strong>{admin_name}</strong>).<br/>"
        f"To keep LMS provisioning, Live Online PCP sessions, and Examination schedules aligned for "
        f"<strong>{university_name}</strong> (<strong>{intake_batch}</strong>), please coordinate with the university "
        f"and share/upload the official Academic Calendar on the portal.<br/><br/>"
        f"<em>Automated Governance Cadence: If the system is not updated with the official calendar, "
        f"an automated reminder will trigger every <strong>5 working days</strong> (Next Scheduled Reminder: <strong>{next_rem_dt.strftime('%d %b %Y')}</strong>).</em>"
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
        cta_note="Once received from the university, upload the official calendar in Step 1 (Upload & Extract) to stop 5-working-day reminders.",
        cc_recipients=get_dynamic_cc_for_dept("ALLIANCE_PARTNER"),
    )


def generate_provisional_ytbp_schedule(university_name: str, intake_batch: str, program_name: str = "MBA") -> list:
    """Generates a provisional YTBP baseline schedule so internal teams stay aligned until the official calendar arrives."""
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
    """
    Sends the formal SLA Commitment email individually to each assigned member
    (with Reporting Manager CC) matching the exact approved subject, greeting, deliverable bullets,
    Required Actions, and Governance Note.
    """
    clean_recipients = sorted(list({r.strip().lower() for r in (recipients or []) if r and "@" in r}))
    clean_cc = sorted(
        list({c.strip().lower() for c in (cc_recipients or []) if c and "@" in c and c.strip().lower() not in clean_recipients})
    )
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

    # Build plain-text and HTML deliverable blocks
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
                    f"1. Access the University Academic Command Portal: https://university-academic-command-ad99.streamlit.app/\n"
                    f"2. Navigate to Step 4 (LMS → Session → Exam).\n"
                    f"3. Select your committed internal completion date for each assigned task and click \"Commit Deadline & Notify Admin\".\n"
                    f"4. Upon completion of the deliverable, select \"Mark Completed & Notify Admin\" to update the live SLA tracker.\n\n"
                    f"Governance Note: To maintain clear accountability and auditability, these tasks are role-locked to your department. "
                    f"Kindly submit your committed completion dates within 24 hours of receiving this notice.\n\n"
                    f"Best regards,\n"
                    f"Academic Operations & Governance Desk\n"
                    f"University Academic Command Portal\n"
                )

                html_body = f"""
                <div style="font-family:'Segoe UI',Arial,sans-serif;max-width:650px;margin:auto;padding:26px;border:1px solid #e2e8f0;border-radius:14px;background:#ffffff;color:#1e293b;font-size:13.5px;line-height:1.6;">
                    <p style="margin:0 0 14px 0;">Dear <strong>{member_name}</strong>,</p>
                    <p style="margin:0 0 14px 0;">
                        Please be advised that the official Academic Calendar for <strong>{university_name}</strong>
                        (<strong>{batch_str}</strong> | <strong>{session_str}</strong>) has been verified and published on the
                        University Academic Command Portal by <strong>{admin_name}</strong>.
                    </p>
                    <p style="margin:0 0 12px 0;">
                        In alignment with the university schedule, the following deliverable(s) have been assigned to you under <strong>{department_name}</strong>:
                    </p>
                    {deliverables_html_block}
                    <p style="margin:16px 0 8px 0;font-weight:700;color:#0f172a;">Required Actions:</p>
                    <ol style="margin:0 0 16px 0;padding-left:22px;color:#334155;">
                        <li>Access the University Academic Command Portal: <a href="https://university-academic-command-ad99.streamlit.app/" style="color:#4338ca;font-weight:600;">https://university-academic-command-ad99.streamlit.app/</a></li>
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
                        University Academic Command Portal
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
    """Dispatches dynamic workflow emails (with optional Reporting Manager CC) and logs the dispatch."""
    clean_recipients = sorted(list({r.strip().lower() for r in (recipients or []) if r and "@" in r}))
    clean_cc = sorted(
        list({c.strip().lower() for c in (cc_recipients or []) if c and "@" in c and c.strip().lower() not in clean_recipients})
    )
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
        plain_lines = "\n".join(
            f"- [{t.get('university','')}] {t.get('title','')} | Uni Window: {t.get('displayDate','')} | Manager Deadline: {t.get('managerDeadline') or 'Pending'} | Status: {t.get('status','')}"
            for t in task_rows
        )

        msg = EmailMessage()
        msg["Subject"] = subject
        msg["From"] = f"Academic Command Portal <{smtp_cfg['from_email']}>"
        msg["To"] = ", ".join(clean_recipients)
        if clean_cc:
            msg["Cc"] = ", ".join(clean_cc)
        msg.set_content(
            f"{headline}\n\n{body_intro}\n\nTasks:\n{plain_lines}\n\n{cta_note}\nPortal URL: https://university-academic-command-ad99.streamlit.app/\n"
        )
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
                    Portal Link: <a href="https://university-academic-command-ad99.streamlit.app/">Open University Academic Command Portal</a>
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
# INITIAL SEED DATA (UNIVERSITIES, ACTIVITIES, DEPOSITORY)
# ============================================================================
def get_initial_universities():
    return [
        {
            "id": "dypu",
            "name": "D.Y. Patil Deemed to be University, Navi Mumbai",
            "shortName": "DYPU",
            "location": "Navi Mumbai, Maharashtra",
            "accreditation": "NAAC A++ | UGC-DEB Entitled",
            "programs": ["BBA", "BCA", "MBA", "MCA"],
            "specializations": ["General", "Finance", "Marketing", "Human Resource", "Data Science", "IT & Systems"],
        },
        {
            "id": "jain",
            "name": "Jain (Deemed-to-be University), Bengaluru",
            "shortName": "JAIN",
            "location": "Bengaluru, Karnataka",
            "accreditation": "NAAC A++ | UGC-DEB Entitled",
            "programs": ["BBA", "BCA", "B.Com", "MBA", "MCA", "M.Com", "MA English", "MA JMC"],
            "specializations": ["General", "Finance", "Marketing", "Human Resource", "Business Analytics", "Information Technology"],
        },
        {
            "id": "muj",
            "name": "Manipal University Jaipur",
            "shortName": "MUJ",
            "location": "Jaipur, Rajasthan",
            "accreditation": "NAAC A+ | UGC-DEB Entitled",
            "programs": ["BBA", "BCA", "B.Com", "MBA", "MCA", "M.Com", "MA JMC"],
            "specializations": ["General", "Finance", "Marketing", "Analytics & Data Science", "Journalism & Mass Comm"],
        },
        {
            "id": "smu",
            "name": "Sikkim Manipal University",
            "shortName": "SMU",
            "location": "Gangtok, Sikkim",
            "accreditation": "NAAC A+ | UGC-DEB Entitled",
            "programs": ["BA", "B.Com", "MBA", "MCA", "M.Com", "MA English", "MA Sociology", "MA Political Science"],
            "specializations": ["General", "Finance", "Marketing", "HRM", "English", "Sociology", "Political Science"],
        },
        {
            "id": "svu",
            "name": "Sri Venkateswara University (CDOE), Tirupati",
            "shortName": "SVU",
            "location": "Tirupati, Andhra Pradesh",
            "accreditation": "NAAC A+ (3.31) | UGC-DEB Recognised",
            "programs": ["BA", "B.Com", "M.Com", "MA Economics", "MA English", "M.Sc Mathematics"],
            "specializations": ["General", "Accounting & Taxation", "Applied Economics", "Literature", "Pure Mathematics"],
        },
        {
            "id": "kuk",
            "name": "Kurukshetra University (CDOE)",
            "shortName": "KUK",
            "location": "Kurukshetra, Haryana",
            "accreditation": "NAAC A++ | UGC-DEB Entitled",
            "programs": ["BA", "B.Com", "BBA", "BCA", "B.Sc", "MBA", "MCA", "M.Com", "MA Mass Comm", "MA English", "MA Political Science", "M.Sc Geography"],
            "specializations": ["General", "Financial Management", "International Business", "Computer Applications", "Mass Communication"],
        },
        {
            "id": "vgu",
            "name": "Vivekananda Global University",
            "shortName": "VGU",
            "location": "Jaipur, Rajasthan",
            "accreditation": "NAAC A+ | UGC-DEB Entitled",
            "programs": ["BA", "BBA", "BCA", "MBA", "MCA", "M.Sc Mathematics", "MA English", "MA JMC"],
            "specializations": ["General", "Finance", "Marketing", "Data Science", "Journalism & Mass Comm"],
        },
        {
            "id": "vistas",
            "name": "VISTAS (Vels Institute of Science, Technology & Advanced Studies)",
            "shortName": "VISTAS",
            "location": "Chennai, Tamil Nadu",
            "accreditation": "NAAC A | UGC-DEB Approved",
            "programs": ["BBA", "BCA", "B.Com", "BA English", "BA Economics", "MBA", "MCA"],
            "specializations": ["General", "Logistics & Supply Chain", "Business Analytics", "Finance", "Economics"],
        },
        {
            "id": "cutn",
            "name": "Central University of Tamil Nadu (CDOE)",
            "shortName": "CUTN",
            "location": "Thiruvarur, Tamil Nadu",
            "accreditation": "Central University | UGC-DEB Approved",
            "programs": ["BBA", "B.Com", "B.Sc", "MA English", "MA Economics", "M.Com", "M.Sc Mathematics"],
            "specializations": ["General", "Commerce", "Applied Economics", "Literature", "Pure Mathematics"],
        },
    ]


def get_initial_activities():
    return [
        {
            "id": "dypu-s1-1",
            "university": "D.Y. Patil Deemed to be University, Navi Mumbai",
            "admissionBatch": "Jan 2027",
            "academicSession": "Jan 2027 – June 2027",
            "program": "MBA",
            "specialization": "General",
            "semester": "Sem 1",
            "department": "LMS Operations",
            "category": "Orientation & Onboarding",
            "title": "Orientation Session & New LMS Access (Within 48 Hrs of Fee/Doc Verification)",
            "startDate": "2027-01-05",
            "endDate": "2027-01-31",
            "displayDate": "January 2027 (LMS within 48 Hours)",
            "status": "Completed",
            "owner": "LMS Manager",
            "notes": "Subject to receipt of all mandatory documents, fee payment & eligibility norms.",
            "deptPlans": [
                {"dept": "LMS Operations", "task": "Configure automated 48-hr LMS credentials & e-SLM modules", "dueDate": "2027-01-07", "status": "Completed"},
                {"dept": "Online Session Dept", "task": "Host live welcome webinar & LMS walkthrough", "dueDate": "2027-01-12", "status": "Completed"},
            ],
            "closureProof": None,
        },
        {
            "id": "dypu-s1-2",
            "university": "D.Y. Patil Deemed to be University, Navi Mumbai",
            "admissionBatch": "Jan 2027",
            "academicSession": "Jan 2027 – June 2027",
            "program": "MBA",
            "specialization": "General",
            "semester": "Sem 1",
            "department": "Online Session Dept",
            "category": "Live Online Sessions / PCP",
            "title": "Live Online Sessions & Discussion Forums",
            "startDate": "2027-02-01",
            "endDate": "2027-05-10",
            "displayDate": "Feb 2027 to May 2027",
            "status": "In Progress",
            "owner": "Online Session Manager",
            "notes": "Weekend live lectures & moderated discussion forums as per website schedule.",
            "deptPlans": [
                {"dept": "Online Session Dept", "task": "Publish Feb-May Zoom/Teams session timetable on portal", "dueDate": "2027-01-28", "status": "Completed"},
                {"dept": "LMS Operations", "task": "Sync recorded lecture links within 24 hrs of each live class", "dueDate": "2027-05-10", "status": "In Progress"},
            ],
            "closureProof": None,
        },
        {
            "id": "dypu-s1-3",
            "university": "D.Y. Patil Deemed to be University, Navi Mumbai",
            "admissionBatch": "Jan 2027",
            "academicSession": "Jan 2027 – June 2027",
            "program": "MBA",
            "specialization": "General",
            "semester": "Sem 1",
            "department": "Exam Department",
            "category": "Internal Marks / CIA / Assignments",
            "title": "Continuous Internal Evaluation (CIA) Assignment Submission Cutoff",
            "startDate": "2027-04-15",
            "endDate": "2027-05-14",
            "displayDate": "Submission Before 14th May 2027",
            "status": "Action Required",
            "owner": "Exam Manager",
            "notes": "Hard deadline for Sem 1 CIA assignments on LMS before end-term exam hall ticket generation.",
            "deptPlans": [
                {"dept": "LMS Operations", "task": "Enable CIA rubric grading & plagiarism check on LMS", "dueDate": "2027-04-14", "status": "Completed"},
                {"dept": "Exam Department", "task": "Lock CIA internal marks & export to Examination ERP", "dueDate": "2027-05-16", "status": "Planned"},
            ],
            "closureProof": None,
        },
        {
            "id": "dypu-s1-4",
            "university": "D.Y. Patil Deemed to be University, Navi Mumbai",
            "admissionBatch": "Jan 2027",
            "academicSession": "Jan 2027 – June 2027",
            "program": "MBA",
            "specialization": "General",
            "semester": "Sem 1",
            "department": "Exam Department",
            "category": "Term-End Examinations",
            "title": "1st Semester End Online Examinations",
            "startDate": "2027-05-15",
            "endDate": "2027-05-31",
            "displayDate": "15th May 2027 – 31st May 2027",
            "status": "Planned",
            "owner": "Exam Manager",
            "notes": "AI-proctored online examination window for Jan 2027 Sem 1 cohort.",
            "deptPlans": [],
            "closureProof": None,
        },
        {
            "id": "dypu-s1-5",
            "university": "D.Y. Patil Deemed to be University, Navi Mumbai",
            "admissionBatch": "Jan 2027",
            "academicSession": "Jan 2027 – June 2027",
            "program": "MBA",
            "specialization": "General",
            "semester": "Sem 1",
            "department": "Exam Department",
            "category": "Results & Progression",
            "title": "Sem 1 Result Declaration & Sem 2 Commencement",
            "startDate": "2027-06-15",
            "endDate": "2027-07-05",
            "displayDate": "Results: June 2027 | Sem 2 Start: July 2027",
            "status": "YTBP",
            "owner": "Exam Manager",
            "notes": "Exact result date YTBP; cohort promotes to Sem 2 in July 2027.",
            "deptPlans": [],
            "closureProof": None,
        },
        {
            "id": "dypu-s2-1",
            "university": "D.Y. Patil Deemed to be University, Navi Mumbai",
            "admissionBatch": "July 2026",
            "academicSession": "July 2026 – June 2027",
            "program": "MBA",
            "specialization": "Finance",
            "semester": "Sem 2",
            "department": "LMS Operations",
            "category": "Orientation & Onboarding",
            "title": "Sem 2 Session Start & LMS Course Rollover",
            "startDate": "2027-01-05",
            "endDate": "2027-01-31",
            "displayDate": "January 2027",
            "status": "Completed",
            "owner": "LMS Manager",
            "notes": "New LMS access within 48 hours of Sem 2 fee & eligibility verification.",
            "deptPlans": [],
            "closureProof": None,
        },
        {
            "id": "dypu-s2-2",
            "university": "D.Y. Patil Deemed to be University, Navi Mumbai",
            "admissionBatch": "July 2026",
            "academicSession": "July 2026 – June 2027",
            "program": "MBA",
            "specialization": "Finance",
            "semester": "Sem 2",
            "department": "Online Session Dept",
            "category": "Live Online Sessions / PCP",
            "title": "Sem 2 Live Online Sessions & Discussion Forums",
            "startDate": "2027-02-01",
            "endDate": "2027-05-10",
            "displayDate": "Feb 2027 to May 2027",
            "status": "In Progress",
            "owner": "Online Session Manager",
            "notes": "Core & Finance elective live classes.",
            "deptPlans": [],
            "closureProof": None,
        },
        {
            "id": "dypu-s2-3",
            "university": "D.Y. Patil Deemed to be University, Navi Mumbai",
            "admissionBatch": "July 2026",
            "academicSession": "July 2026 – June 2027",
            "program": "MBA",
            "specialization": "Finance",
            "semester": "Sem 2",
            "department": "Exam Department",
            "category": "Term-End Examinations",
            "title": "2nd Semester End Online Exams & Sem 3 Progression",
            "startDate": "2027-05-15",
            "endDate": "2027-05-31",
            "displayDate": "15th May 2027 – 31st May 2027 (Results: June 2027)",
            "status": "Planned",
            "owner": "Exam Manager",
            "notes": "Sem 3 commences July 2027.",
            "deptPlans": [],
            "closureProof": None,
        },
        {
            "id": "svu-s1-1",
            "university": "Sri Venkateswara University (CDOE), Tirupati",
            "admissionBatch": "July 2026",
            "academicSession": "July 2026 – June 2027",
            "program": "M.Com",
            "specialization": "Accounting & Taxation",
            "semester": "Sem 1",
            "department": "LMS Operations",
            "category": "Orientation & Onboarding",
            "title": "Commencement of Semester-I & PG Orientation / Induction",
            "startDate": "2026-10-17",
            "endDate": "2026-10-17",
            "displayDate": "17th October 2026",
            "status": "Completed",
            "owner": "LMS Manager",
            "notes": "Mandatory orientation and induction for all PG programs.",
            "deptPlans": [],
            "closureProof": None,
        },
        {
            "id": "svu-s1-2",
            "university": "Sri Venkateswara University (CDOE), Tirupati",
            "admissionBatch": "July 2026",
            "academicSession": "July 2026 – June 2027",
            "program": "M.Com",
            "specialization": "Accounting & Taxation",
            "semester": "Sem 1",
            "department": "Online Session Dept",
            "category": "Live Online Sessions / PCP",
            "title": "Commencement to Completion of PCP Live Academic Classes",
            "startDate": "2026-10-23",
            "endDate": "2027-01-31",
            "displayDate": "23rd Oct 2026 – 31st Jan 2027",
            "status": "In Progress",
            "owner": "Online Session Manager",
            "notes": "Personal Contact Program (PCP) live online sessions + expert sessions on LMS.",
            "deptPlans": [],
            "closureProof": None,
        },
        {
            "id": "svu-s1-3",
            "university": "Sri Venkateswara University (CDOE), Tirupati",
            "admissionBatch": "July 2026",
            "academicSession": "July 2026 – June 2027",
            "program": "M.Com",
            "specialization": "Accounting & Taxation",
            "semester": "Sem 1",
            "department": "LMS Operations",
            "category": "Internal Marks / CIA / Assignments",
            "title": "Continuous Assessment Internal Assignments Window on LMS",
            "startDate": "2026-12-15",
            "endDate": "2027-02-14",
            "displayDate": "15th Dec 2026 – 14th Feb 2027",
            "status": "Planned",
            "owner": "LMS Manager",
            "notes": "Last date of Internal Assignment submission on LMS is 14th February 2027.",
            "deptPlans": [],
            "closureProof": None,
        },
        {
            "id": "svu-s1-4",
            "university": "Sri Venkateswara University (CDOE), Tirupati",
            "admissionBatch": "July 2026",
            "academicSession": "July 2026 – June 2027",
            "program": "M.Com",
            "specialization": "Accounting & Taxation",
            "semester": "Sem 1",
            "department": "Exam Department",
            "category": "Term-End Examinations",
            "title": "Sem-I Term End Online Examination & Result Declaration",
            "startDate": "2027-03-03",
            "endDate": "2027-04-20",
            "displayDate": "Exams: 03 Mar 2027 | Results: 20 Apr 2027",
            "status": "Planned",
            "owner": "Exam Manager",
            "notes": "Mock test: 27 Feb 2027; Sem 2 tentative start: 21st March 2027.",
            "deptPlans": [],
            "closureProof": None,
        },
    ]


def get_initial_depository():
    return [
        {
            "id": "dep-dypu-jan27",
            "university": "D.Y. Patil Deemed to be University, Navi Mumbai",
            "admissionBatch": "Jan 2027 & July 2026",
            "academicSession": "Jan 2027 – June 2027",
            "semester": "Sem 1 to Sem 6",
            "fileName": "Academic Calendar (Jan 27).pdf",
            "sourceType": "PDF Upload",
            "sourceUrl": "local://Academic Calendar (Jan 27).pdf",
            "uploadedBy": "Admin Portal Manager",
            "uploadedAt": "2026-12-08 10:15 AM",
            "extractedCount": 8,
            "status": "Verified & Archived",
            "linkedReports": [
                {
                    "reportName": "DYPU_Jan2027_Master_Activity_Schedule.csv",
                    "reportType": "CSV Schedule",
                    "generatedAt": "2026-12-08 10:18 AM",
                    "generatedBy": "Admin Portal Manager",
                    "departmentScope": "All Departments",
                }
            ],
        },
        {
            "id": "dep-svu-jul26",
            "university": "Sri Venkateswara University (CDOE), Tirupati",
            "admissionBatch": "July 2026",
            "academicSession": "July 2026 – June 2027",
            "semester": "Sem 1 to Sem 4",
            "fileName": "SVU Academic Callender (1).pdf",
            "sourceType": "PDF Upload",
            "sourceUrl": "local://SVU Academic Callender (1).pdf",
            "uploadedBy": "Admin Portal Manager",
            "uploadedAt": "2026-12-08 10:30 AM",
            "extractedCount": 4,
            "status": "Verified & Archived",
            "linkedReports": [
                {
                    "reportName": "SVU_July2026_PG_PCP_and_Exam_Plan.csv",
                    "reportType": "CSV Schedule",
                    "generatedAt": "2026-12-08 10:35 AM",
                    "generatedBy": "Online Session Manager",
                    "departmentScope": "Online Session & Exam",
                }
            ],
        },
        {
            "id": "dep-kuk-2026",
            "university": "Kurukshetra University (CDOE)",
            "admissionBatch": "July 2026 & Jan 2026",
            "academicSession": "July 2026 – June 2027",
            "semester": "Sem 1 & Sem 2",
            "fileName": "KUK_Jan and July 26.pdf",
            "sourceType": "Google Drive Sync",
            "sourceUrl": "https://drive.google.com/drive/folders/kuk-cdoe-2026",
            "uploadedBy": "Admin Portal Manager",
            "uploadedAt": "2026-12-08 10:42 AM",
            "extractedCount": 2,
            "status": "Pending Full Extraction",
            "linkedReports": [],
        },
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
if "quick_pill" not in st.session_state:
    st.session_state.quick_pill = "All"
if "notification_rules" not in st.session_state:
    # Dynamic notification recipient lists configurable by Admin Portal Manager
    st.session_state.notification_rules = {
        "LMS Operations": [
            u["email"] for u in st.session_state.authorized_users if u["role"] == "LMS_MANAGER"
        ],
        "Online Session Dept": [
            u["email"] for u in st.session_state.authorized_users if u["role"] == "SESSION_MANAGER"
        ],
        "Exam Department": [
            u["email"] for u in st.session_state.authorized_users if u["role"] == "EXAM_MANAGER"
        ],
        "Academic Audit": [
            u["email"] for u in st.session_state.authorized_users if u["role"] == "AUDITOR"
        ],
        "ADMIN_UPDATES": [
            u["email"] for u in st.session_state.authorized_users if u["role"] == "ADMIN_PORTAL_MANAGER"
        ],
    }
if "notification_cc_rules" not in st.session_state:
    # Reporting Manager CC lists per department/event (configurable by Admin Portal Manager)
    default_admin_cc = [
        u["email"] for u in st.session_state.authorized_users if u["role"] == "ADMIN_PORTAL_MANAGER"
    ]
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
    # University-wise Alliance Partner email directory (configurable by Admin)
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
    # Tracks 5-working-day follow-up cadence for universities awaiting calendar/schedule updates
    today_iso = date.today().isoformat()
    next_5wd_iso = add_working_days(date.today(), 5).isoformat()
    st.session_state.alliance_reminder_tracker = {
        f"{u['name']}||July 2026": {
            "university": u["name"],
            "intakeBatch": "July 2026",
            "allianceEmails": ", ".join(get_alliance_partners_for_uni(u["name"])),
            "lastSentDate": today_iso,
            "nextReminderDate": today_iso,  # Due today so Admin can test/run 5-working-day trigger immediately
            "reminderCount": 1,
            "status": "Awaiting Official Calendar Update",
        }
        for u in st.session_state.universities
        if u["name"]
        not in {
            "D.Y. Patil Deemed to be University, Navi Mumbai",
            "Sri Venkateswara University (CDOE), Tirupati",
        }
    }


# ============================================================================
# VIEW 1: CREDENTIAL-BASED OTP & INSTITUTIONAL SSO LOGIN GATEWAY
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
            <h2>🎓 Multi-University Academic Command &amp; Depository Portal</h2>
            <p>Credential-Verified Access Gateway • OTP Authentication with Role &amp; University Rights Control</p>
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
                "3. **Role-Based Workspace Routing:** Upon verification, you are automatically routed to your assigned operational module (*LMS Operations*, *Online Session Dept*, *Exam Department*, or *Admin Command*).\n\n"
                "4. **Access & Troubleshooting:** If you see an *Access Denied* message or need university/department permissions updated, contact your **Admin Portal Manager**."
            )

    with col_auth:
        st.subheader("Academic Delivery Team Login")

        st.info("🎓 **University Academic Command Portal**")

        identifier = st.text_input(
            "Registered Email ID or Mobile Number",
            value=st.session_state.authorized_users[0]["email"] if st.session_state.authorized_users else "admin@university-ops.edu.in",
            placeholder="Enter your authorized email or +91 mobile number",
        )

        if st.button("Send 6-Digit Verification OTP", type="primary", use_container_width=True):
            matched_user = find_authorized_user(identifier)
            if not matched_user:
                st.error(
                    "Access Denied: This email/mobile is not registered or is inactive. Contact your Admin Portal Manager."
                )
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
            u_dept_lbl = (
                ", ".join(ROLE_PERMISSIONS[u_rec["role"]]["allowed_departments"])
                or "Academic Audit"
            )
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
                    st.session_state.current_user = {
                        **u_rec,
                        "roleLabel": role_lbl,
                        "authMethod": "6-Digit OTP Verified",
                    }
                    st.session_state.otp_challenge = None
                    # Default non-admin department managers straight to their execution stage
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
    """
    Enforces strict role-locked task ownership:
    - Examination tasks can ONLY be updated by Exam Manager (or Admin).
    - Online Session tasks can ONLY be updated by Online Session Manager (or Admin).
    - LMS tasks can ONLY be updated by LMS Manager (or Admin).
    - Audit tasks can ONLY be updated by Academic Auditor (or Admin).
    """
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

# --- LEFT SIDEBAR: USER PROFILE & VERTICAL FUNCTION NAVIGATION ---
with st.sidebar:
    st.markdown(f"### 👤 {user['name']}")
    st.success(f"**{user['roleLabel']}**")
    st.caption(f"Email: `{user['email']}`")
    st.caption(
        f"**Dept:** {', '.join(perms['allowed_departments']) if perms['allowed_departments'] else 'Read-Only Audit'}"
    )

    st.divider()
    st.markdown("#### 🧭 Workspace Navigation")
    stage_indices = [item[0] for item in STAGE_NAV_ITEMS]
    stage_labels_map = {item[0]: item[1] for item in STAGE_NAV_ITEMS}
    current_idx_pos = (
        stage_indices.index(st.session_state.active_stage_idx)
        if st.session_state.active_stage_idx in stage_indices
        else 0
    )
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
        try:
            if hasattr(st, "user") and getattr(st.user, "is_logged_in", False) and hasattr(st, "logout"):
                st.logout()
        except Exception:
            pass
        st.rerun()

# Top Header Banner
st.markdown(
    f"""
    <div class="main-header">
        <h2>🎓 Multi-University Academic Command &amp; Depository ({len(st.session_state.universities)} Universities Active)</h2>
        <p>Active Role: <strong>{user['roleLabel']}</strong> &nbsp;|&nbsp; Use the left sidebar to switch modules and the top bar to filter University, Batch &amp; Program</p>
    </div>
    """,
    unsafe_allow_html=True,
)

# --- TOP HORIZONTAL FILTER BAR: UNIVERSITY / BATCH / PROGRAM / DEPT / STATUS ---
permitted_uni_names = [
    u["name"]
    for u in st.session_state.universities
    if "ALL" in allowed_unis or u["name"] in allowed_unis
]
uni_options = (["All"] + permitted_uni_names) if len(permitted_uni_names) > 1 else permitted_uni_names
default_uni_idx = 0
if st.session_state.get("jump_to_uni") in uni_options:
    default_uni_idx = uni_options.index(st.session_state.pop("jump_to_uni"))

batches = ["All"] + sorted(list({a["admissionBatch"] for a in st.session_state.activities}))
sessions = ["All"] + sorted(list({a["academicSession"] for a in st.session_state.activities}))
programs = ["All"] + sorted(
    list(
        {a["program"] for a in st.session_state.activities}.union(
            {p for u in st.session_state.universities for p in u.get("programs", [])}
        )
    )
)
depts = ["All", "LMS Operations", "Online Session Dept", "Exam Department"]

with st.container(border=True):
    tf1, tf2, tf3, tf4, tf5, tf6 = st.columns([1.7, 1.15, 1.1, 1.25, 1.1, 1.2])
    sel_uni = tf1.selectbox("🏛️ University", uni_options, index=default_uni_idx)
    sel_batch = tf2.selectbox("📅 Batch", batches)
    sel_program = tf3.selectbox("🎓 Program", programs)
    sel_dept = tf4.selectbox("🏢 Department", depts)
    sel_status = tf5.selectbox("📌 Status", ["All"] + ALL_STATUS_OPTIONS)
    search_q = tf6.text_input("🔎 Search", placeholder="CIA, PCP, Bridge...")

sel_session = "All"
sel_spec = "All"
sel_sem = "All"

# Filter activities (enforcing user's university scope)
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

# Role-Specific Guided Action Banner (Simplified 1-line prompt)
uploaded_uni_count = len({d["university"] for d in st.session_state.depository})
total_uni_count = len(st.session_state.universities)
closed_act_count = sum(1 for a in filtered_activities if a["status"] in ["Closed / Verified", "Completed"])
role_editable_pending = [
    a for a in filtered_activities if can_user_edit_activity(a) and a["status"] not in ["Closed / Verified", "Completed"]
]

if user["role"] == "ADMIN_PORTAL_MANAGER" and (total_uni_count - uploaded_uni_count) > 0:
    g_c1, g_c2 = st.columns([3.5, 1])
    g_c1.info(
        f"💡 **Next Step:** **{total_uni_count - uploaded_uni_count} university(s)** still need calendar upload in **1️⃣ Upload & Extract**."
    )
    if g_c2.button("➡️ Upload Calendar", use_container_width=True):
        st.session_state.active_stage_idx = 0
        st.rerun()
elif role_editable_pending:
    g_c1, g_c2 = st.columns([3.5, 1])
    g_c1.info(
        f"💡 **Your Action Queue:** **{len(role_editable_pending)} active milestone(s)** assigned to **{', '.join(perms['allowed_departments'])}**."
    )
    if g_c2.button("➡️ Record HOD Outcome", use_container_width=True):
        st.session_state.active_stage_idx = 4
        st.rerun()

# KPI Metrics Row
k1, k2, k3, k4, k5 = st.columns(5)
k1.metric("Planned Milestones", len(filtered_activities))
k2.metric(
    "Live / PCP Blocks",
    sum(1 for a in filtered_activities if a["category"] in ["Live Online Sessions / PCP", "Orientation & Onboarding"]),
)
k3.metric(
    "CIA / Internal Marks",
    sum(1 for a in filtered_activities if a["category"] == "Internal Marks / CIA / Assignments"),
)
k4.metric(
    "Closed / Verified",
    f"{closed_act_count}/{len(filtered_activities)}",
)
k5.metric("Depository Vault Docs", len(st.session_state.depository))

st.divider()
active_stage = st.session_state.active_stage_idx


# ============================================================================
# STAGE 1 (idx=0): CALENDAR UPLOAD & AUTO-EXTRACTION + INLINE NEW UNIVERSITY
# ============================================================================
if active_stage == 0:
    st.subheader("Step 1 of 6: Academic Calendar Upload & Auto-Extraction")
    st.caption("Upload a university calendar PDF/DOCX/CSV or paste a Google Drive link to auto-extract milestones & programs, then proceed to Step 2.")
    if not perms["can_upload_calendar"]:
        st.warning(
            f"🔒 **Permission Restricted:** Your credentials (**{user['roleLabel']}**) do not permit uploading master university calendars or onboarding new universities. Only **Admin Portal Managers** have calendar ingestion rights."
        )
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
                    if not removable_unis:
                        st.info("No universities available to remove.")
                    else:
                        uni_to_remove = st.selectbox("Select University to Remove", removable_unis)
                        also_purge_records = st.checkbox(
                            "Also remove its scheduled milestones & depository records",
                            value=True,
                        )
                        if st.form_submit_button("Confirm Remove University", type="primary"):
                            st.session_state.universities = [
                                u for u in st.session_state.universities if u["name"] != uni_to_remove
                            ]
                            if also_purge_records:
                                st.session_state.activities = [
                                    a for a in st.session_state.activities if a["university"] != uni_to_remove
                                ]
                                st.session_state.depository = [
                                    d for d in st.session_state.depository if d["university"] != uni_to_remove
                                ]
                            st.success(f"Removed '{uni_to_remove}' from the university list!")
                            st.rerun()

            c1, c2 = st.columns(2)
            picked_batch = c1.selectbox(
                "2️⃣ Admission Batch",
                ["Auto-Detect from Calendar", "July 2026", "Jan 2027", "Jan 2026", "July 2025", "July 2027"],
            )
            ext_batch = "July 2026" if picked_batch == "Auto-Detect from Calendar" else picked_batch
            ext_session = c2.text_input(
                "3️⃣ Academic Session",
                value="Auto-Detect per Semester (2026–2028)"
                if picked_batch == "Auto-Detect from Calendar"
                else (
                    f"Jan {ext_batch.split()[-1]} – June {ext_batch.split()[-1]}"
                    if ext_batch.startswith("Jan")
                    else f"July {ext_batch.split()[-1]} – June {int(ext_batch.split()[-1]) + 1}"
                ),
            )
            auto_segregate = st.checkbox(
                "🔀 Auto-Segregate All Semesters, Batches & Academic Years from File",
                value=True,
                help="Automatically detects multi-semester sections (Sem 1–Sem 6), intake batches (July 2026 / Jan 2027), and academic years (2026–2027, 2027–2028) across the entire file.",
            )

            c3, c4, c5 = st.columns(3)
            selected_uni_obj = next(
                (u for u in st.session_state.universities if u["name"] == chosen_uni), None
            )
            if selected_uni_obj and selected_uni_obj.get("programs"):
                prog_choices = ["Auto-Detect from Calendar"] + selected_uni_obj["programs"] + ["+ Custom Program..."]
                picked_prog = c3.selectbox("4️⃣ Program", prog_choices)
                ext_prog = (
                    c3.text_input("Custom Program Name", value="")
                    if picked_prog == "+ Custom Program..."
                    else ("" if picked_prog == "Auto-Detect from Calendar" else picked_prog)
                )
            else:
                picked_prog = c3.selectbox(
                    "4️⃣ Program",
                    ["Auto-Detect from Calendar", "MBA", "MCA", "BBA", "BCA", "B.Com", "M.Com", "BA", "B.Sc", "+ Custom Program..."],
                )
                ext_prog = (
                    c3.text_input("Custom Program Name", value="")
                    if picked_prog == "+ Custom Program..."
                    else ("" if picked_prog == "Auto-Detect from Calendar" else picked_prog)
                )
            ext_spec = c4.text_input("5️⃣ Specialization", value="General")
            picked_sem = c5.selectbox(
                "6️⃣ Semester",
                ["Auto-Detect All Semesters", "Sem 1", "Sem 2", "Sem 3", "Sem 4", "Sem 5", "Sem 6"],
            )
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
                gdrive_url = st.text_input(
                    "Google Drive File or Shared Folder URL",
                    placeholder="https://drive.google.com/file/d/... or /folders/...",
                )

            sample_btn = st.button("📋 Load Sample KUK Calendar Text")
            if sample_btn:
                st.session_state["sample_cal_txt"] = (
                    "Kurukshetra University (CDOE) July 2026 Batch - MBA, MCA & B.Com\n"
                    "Orientation & LMS Activation: 10th August 2026\n"
                    "Live Online PCP Sessions: 18th August 2026 to 20th November 2026\n"
                    "Continuous Internal Assessment (CIA) Submission: Before 25th November 2026\n"
                    "Term End Online Examination: 05th December 2026 to 22nd December 2026\n"
                    "Result Declaration: January 2027"
                )

            raw_cal_text = st.text_area(
                "Extracted / Pasted Calendar Text",
                value=st.session_state.get("sample_cal_txt", ""),
                height=120,
            )

            if st.button("⚡ Run Auto-Extraction Engine", type="primary", use_container_width=True):
                file_text = extract_text_from_uploaded_file(uploaded_cal_file)
                drive_fetched_text = ""
                if source_mode == "Google Drive Link" and gdrive_url.strip():
                    ok_drive, fetched_body = fetch_public_google_sheet_or_doc(gdrive_url)
                    if ok_drive:
                        drive_fetched_text = fetched_body
                        st.info("🔗 Live content fetched directly from Google Drive / Sheet / Doc link!")
                    elif chosen_uni in ["-- Auto-Detect from Document / Link --", "+ Add New University...", "- Remove a University..."] and not raw_cal_text.strip():
                        st.warning(
                            "⚠️ Private Google Drive link cannot be read without public sharing. Select the University from the dropdown above or paste the calendar text below so milestones map to the right university."
                        )
                combined_text = "\n".join(
                    [t for t in [file_text, drive_fetched_text, raw_cal_text, gdrive_url] if t.strip()]
                )
                src_label = (
                    uploaded_cal_file.name
                    if uploaded_cal_file
                    else (gdrive_url if gdrive_url else "Manual Calendar Text")
                )
                target_u = (
                    ""
                    if chosen_uni in ["-- Auto-Detect from Document / Link --", "+ Add New University...", "- Remove a University..."]
                    else chosen_uni
                )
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
                detected_progs_summary = st.session_state.extracted_preview[0].get("detectedPrograms", [])
                detected_batches_summary = sorted(list({x["admissionBatch"] for x in st.session_state.extracted_preview}))
                detected_sems_summary = sorted(list({x["semester"] for x in st.session_state.extracted_preview}))
                st.session_state["last_extract_source"] = {
                    "fileName": uploaded_cal_file.name if uploaded_cal_file else f"GDrive_Import_{'_'.join(detected_batches_summary).replace(' ', '_')}.pdf",
                    "sourceType": "Google Drive Sync" if source_mode == "Google Drive Link" else "File Upload",
                    "sourceUrl": gdrive_url if source_mode == "Google Drive Link" else f"local://{uploaded_cal_file.name if uploaded_cal_file else 'calendar.pdf'}",
                }
                prog_msg = f" | Programs: {', '.join(detected_progs_summary)}" if detected_progs_summary else ""
                sem_msg = f" | Semesters: {', '.join(detected_sems_summary)}"
                batch_msg = f" | Batches: {', '.join(detected_batches_summary)}"
                st.success(f"Extracted {len(st.session_state.extracted_preview)} milestones for {st.session_state.extracted_preview[0]['university']}{batch_msg}{sem_msg}{prog_msg}!")

        with col_right:
            st.markdown("#### Extracted Milestones (Segregated by Semester, Batch & Session)")
            preview_list = st.session_state.extracted_preview
            if not preview_list:
                st.info("Upload a multi-semester calendar file or paste a Google Drive link on the left to preview extracted milestones.")
            else:
                det_progs = preview_list[0].get("detectedPrograms", [])
                if det_progs:
                    st.info(f"🎓 **Programs Extracted from Calendar:** {', '.join(det_progs)}")

                pf1, pf2 = st.columns(2)
                preview_batches = ["All Batches"] + sorted(list({x["admissionBatch"] for x in preview_list}))
                preview_sems = ["All Semesters"] + sorted(list({x["semester"] for x in preview_list}))
                sel_prev_batch = pf1.selectbox("Filter Preview by Batch", preview_batches)
                sel_prev_sem = pf2.selectbox("Filter Preview by Semester", preview_sems)
                filtered_preview = [
                    x
                    for x in preview_list
                    if (sel_prev_batch == "All Batches" or x["admissionBatch"] == sel_prev_batch)
                    and (sel_prev_sem == "All Semesters" or x["semester"] == sel_prev_sem)
                ]
                for item in filtered_preview:
                    st.markdown(
                        f"**`[{item['admissionBatch']} • {item['semester']}]` [{item['department']}]** {item['title']}  \n"
                        f"📅 `{item['displayDate']}` • 🗓️ Session: `{item['academicSession']}` • 🎓 **{item['program']}**"
                    )
                    st.divider()

                sync_mode = st.radio(
                    "Sync Mode (Add vs. Replace Existing Content)",
                    [
                        "➕ Append / Add New Milestones (Keep Existing)",
                        "🔄 Replace Existing Milestones for Matching University / Batch / Semester",
                    ],
                    horizontal=True,
                )

                auto_email_managers = st.checkbox(
                    "📧 Automatically Email Respective Managers (LMS / Session / Exam) to Update Deadlines",
                    value=True,
                    help="Sends an email to the dynamic recipient list configured for each department so managers can commit their internal completion dates.",
                )

                c_s1, c_s2 = st.columns([1.6, 0.7])
                if c_s1.button("✅ Sync to Master Schedule & Notify Managers", type="primary", use_container_width=True):
                    target_u = preview_list[0]["university"]
                    det_progs = preview_list[0].get("detectedPrograms", [])
                    for u_obj in st.session_state.universities:
                        if u_obj["name"] == target_u:
                            for p_item in det_progs:
                                if p_item not in u_obj["programs"]:
                                    u_obj["programs"].append(p_item)

                    if sync_mode.startswith("🔄"):
                        incoming_keys = {
                            (x["university"], x["admissionBatch"], x["semester"]) for x in preview_list
                        }
                        st.session_state.activities = [
                            a
                            for a in st.session_state.activities
                            if (a["university"], a["admissionBatch"], a["semester"]) not in incoming_keys
                        ]

                    # Stamp assignment metadata on every extracted task
                    for task_item in preview_list:
                        task_item.setdefault("managerDeadline", "")
                        task_item.setdefault("managerRemark", "")
                        task_item["assignedBy"] = f"{user['name']} ({user['roleLabel']})"
                        task_item["assignedAt"] = datetime.now().strftime("%Y-%m-%d %I:%M %p")

                    st.session_state.activities = preview_list + st.session_state.activities
                    src_meta = st.session_state.get(
                        "last_extract_source",
                        {"fileName": "Uploaded_Calendar.pdf", "sourceType": "File Upload", "sourceUrl": "local://calendar.pdf"},
                    )
                    batches_in_ext = sorted(list({x["admissionBatch"] for x in preview_list}))
                    for b_lbl in batches_in_ext:
                        b_rows = [x for x in preview_list if x["admissionBatch"] == b_lbl]
                        sems_covered = sorted(list({x["semester"] for x in b_rows}))
                        sem_range_lbl = (
                            f"{sems_covered[0]} to {sems_covered[-1]}" if len(sems_covered) > 1 else sems_covered[0]
                        )
                        sess_covered = sorted(list({x["academicSession"] for x in b_rows}))
                        sess_range_lbl = " & ".join(sess_covered)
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
                            st.session_state.depository = [
                                d
                                for d in st.session_state.depository
                                if not (d["university"] == target_u and d["admissionBatch"] == b_lbl)
                            ]
                        st.session_state.depository.insert(0, new_dep_entry)

                    # Dispatch automated assignment email to each respective manager group (with Reporting Manager CC)
                    email_summaries = []
                    if auto_email_managers:
                        depts_in_upload = sorted(list({x["department"] for x in preview_list}))
                        for dept_key in depts_in_upload:
                            dept_tasks = [x for x in preview_list if x["department"] == dept_key]
                            recips = get_dynamic_recipients_for_dept(dept_key)
                            cc_list = get_dynamic_cc_for_dept(dept_key)
                            ok_mail, mail_msg = send_sla_commitment_email_to_members(
                                recipients=recips,
                                department_name=dept_key,
                                university_name=target_u,
                                admin_name=user["name"],
                                task_rows=dept_tasks,
                                cc_recipients=cc_list,
                            )
                            email_summaries.append(f"{dept_key}: {mail_msg}")

                    # Notify assigned University Alliance Partner(s) & close active 5-working-day reminder loop for synced batch(es)
                    alliance_recips = get_alliance_partners_for_uni(target_u)
                    if alliance_recips:
                        for b_lbl in batches_in_ext:
                            t_key = f"{target_u}||{b_lbl}"
                            if t_key in st.session_state.alliance_reminder_tracker:
                                st.session_state.alliance_reminder_tracker[t_key]["status"] = "✅ Calendar Uploaded (Reminders Stopped)"
                        ok_ap, ap_msg = send_workflow_notification_email(
                            recipients=alliance_recips,
                            subject=f"[Schedule Updated] Academic Calendar Published for {target_u} ({', '.join(batches_in_ext)})",
                            headline=f"University Academic Calendar Synced — {target_u}",
                            body_intro=(
                                f"Dear Alliance Partner,<br/><br/>"
                                f"Admin <strong>{user['name']}</strong> has uploaded and published the academic calendar for "
                                f"<strong>{target_u}</strong> ({', '.join(batches_in_ext)}). "
                                f"Internal LMS, Online Session, and Examination teams have been notified to commit their deadlines, "
                                f"and 5-working-day calendar follow-up reminders for this intake are now closed."
                            ),
                            task_rows=preview_list[:8],
                            cta_note="Please verify the extracted university dates in the portal and flag any university addendum if issued later.",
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

            # Provisional YTBP Baseline Generator for Universities Delaying Official Calendars
            with st.expander("⏳ University Calendar Not Received Yet? Generate Provisional (YTBP) & Trigger Alliance Partner"):
                st.caption(
                    "Creates a provisional YTBP schedule so internal teams stay aligned, emails the assigned University Alliance Partner, "
                    "and activates an automated 5-working-day follow-up reminder until the official calendar is uploaded."
                )
                py_c1, py_c2, py_c3 = st.columns([1.6, 1.0, 1.0])
                prov_uni = py_c1.selectbox(
                    "University Awaiting Calendar",
                    [u["name"] for u in st.session_state.universities],
                    key="prov_ytbp_uni",
                )
                prov_batch = py_c2.selectbox("Intake Batch", ["July 2026", "Jan 2027", "July 2027"], key="prov_ytbp_batch")
                prov_prog = py_c3.text_input("Primary Program", value="MBA", key="prov_ytbp_prog")
                ap_for_prov = get_alliance_partners_for_uni(prov_uni)
                st.caption(f"🤝 Assigned Alliance Partner(s): `{', '.join(ap_for_prov) if ap_for_prov else 'Configure in Users & SSO Rights'}`")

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
                    _, ap_res_msg = send_alliance_partner_schedule_email(
                        university_name=prov_uni,
                        intake_batch=prov_batch,
                        trigger_reason="Provisional YTBP Schedule Activated (Official Calendar Pending)",
                        admin_name=user["name"],
                    )
                    st.success(
                        f"Generated {len(prov_rows)} provisional YTBP milestones for {prov_uni} ({prov_batch}), notified managers, "
                        f"and triggered Alliance Partner email ({ap_res_msg}) with 5-working-day reminders!"
                    )
                    st.rerun()


# ============================================================================
# STAGE 2 (idx=1): ACADEMIC CALENDAR INDEX & MULTI-UNIVERSITY COMMAND
# ============================================================================
elif active_stage == 1:
    if st.session_state.get("last_upload_email_summary"):
        summary_lines = st.session_state.pop("last_upload_email_summary")
        st.success("✅ **Calendar Synced & Manager Notifications Triggered:**\n\n" + "\n".join(f"- {s}" for s in summary_lines))
    st.subheader("Step 2 of 6: Academic Calendar Compliance Index & Multi-University Command")
    st.caption("Tracks uploaded vs. pending university academic calendars segregated by Intake Batch (July 2026 vs. Jan 2027) and synced with the top filters.")

    intake_options = ["All Intakes", "July 2026", "Jan 2027"]
    default_intake_idx = intake_options.index(sel_batch) if sel_batch in intake_options else 0
    intake_filter_tab = st.radio(
        "Segregate Index by Intake Batch",
        intake_options,
        index=default_intake_idx,
        horizontal=True,
    )
    effective_batch = sel_batch if sel_batch != "All" else intake_filter_tab

    # 5-Working-Day Automated Reminder Cadence Engine for University Alliance Partners
    today_str = date.today().isoformat()
    due_reminders = []
    for t_key, t_info in st.session_state.alliance_reminder_tracker.items():
        if t_info.get("status", "").startswith("✅"):
            continue
        uni_has_cal = any(
            d["university"] == t_info["university"]
            and (t_info["intakeBatch"] in d.get("admissionBatch", "") or t_info["intakeBatch"] == "All Intakes")
            for d in st.session_state.depository
        )
        if uni_has_cal:
            t_info["status"] = "✅ Calendar Uploaded (Reminders Stopped)"
            continue
        if t_info.get("nextReminderDate", today_str) <= today_str:
            due_reminders.append(t_info)

    with st.container(border=True):
        rem_c1, rem_c2 = st.columns([2.8, 1.2])
        rem_c1.markdown(
            f"#### 🤝 University Alliance Partner 5-Working-Day Reminder Engine  \n"
            f"**{len(due_reminders)} university intake(s)** are due for a 5-working-day follow-up reminder today (`{today_str}`)."
        )
        if rem_c2.button(
            f"🔔 Dispatch Due 5-Working-Day Reminders ({len(due_reminders)})",
            type="primary",
            disabled=(len(due_reminders) == 0),
            use_container_width=True,
        ):
            dispatched_cnt = 0
            for d_item in due_reminders:
                send_alliance_partner_schedule_email(
                    university_name=d_item["university"],
                    intake_batch=d_item["intakeBatch"],
                    trigger_reason="Automated 5-Working-Day Follow-Up Reminder (Schedule Update Pending)",
                    admin_name=user["name"],
                )
                dispatched_cnt += 1
            st.success(f"Dispatched {dispatched_cnt} Alliance Partner reminder email(s) & scheduled next follow-up in 5 working days!")
            st.rerun()

    index_rows = []
    for u in st.session_state.universities:
        if "ALL" not in allowed_unis and u["name"] not in allowed_unis:
            continue
        if sel_uni != "All" and u["name"] != sel_uni:
            continue
        if sel_program != "All" and sel_program not in u.get("programs", []):
            has_prog_act = any(
                a["university"] == u["name"] and a["program"] == sel_program
                for a in st.session_state.activities
            )
            if not has_prog_act:
                continue

        u_acts = [
            a
            for a in filtered_activities
            if a["university"] == u["name"]
            and (effective_batch in ["All", "All Intakes"] or a["admissionBatch"] == effective_batch)
        ]
        u_deps = [
            d
            for d in st.session_state.depository
            if d["university"] == u["name"]
            and (effective_batch in ["All", "All Intakes"] or effective_batch in d["admissionBatch"])
        ]
        closed_cnt = sum(1 for a in u_acts if a["status"] in ["Closed / Verified", "Completed"])
        cal_uploaded = len(u_deps) > 0
        coverage_pct = 100 if (cal_uploaded and len(u_acts) > 0) else (50 if cal_uploaded else 0)
        closure_pct = int(round((closed_cnt / len(u_acts)) * 100)) if u_acts else 0
        alignment_score = int(round((coverage_pct * 0.6) + (closure_pct * 0.4)))

        ap_emails = get_alliance_partners_for_uni(u["name"])
        trk_batch = "July 2026" if effective_batch in ["All", "All Intakes"] else effective_batch
        trk_rec = st.session_state.alliance_reminder_tracker.get(f"{u['name']}||{trk_batch}", {})
        next_rem_lbl = (
            "✅ Stopped (Uploaded)"
            if cal_uploaded
            else trk_rec.get("nextReminderDate", add_working_days(date.today(), 5).isoformat())
        )

        index_rows.append(
            {
                "University": u["name"],
                "Short Code": u["shortName"],
                "Alliance Partner": ", ".join(ap_emails) if ap_emails else "Not Assigned",
                "Intake Scope": "All Intakes" if effective_batch in ["All", "All Intakes"] else effective_batch,
                "Calendar Status": "✅ Uploaded" if cal_uploaded else "⏳ Pending Upload",
                "Next 5-Working-Day Reminder": next_rem_lbl,
                "Vault Docs": len(u_deps),
                "Extracted Milestones": len(u_acts),
                "HOD Closed": f"{closed_cnt}/{len(u_acts)}",
                "Alignment Index %": alignment_score,
            }
        )

    if not index_rows:
        st.info("No universities match the active top filters.")
    else:
        idx_df = pd.DataFrame(index_rows)
        st.dataframe(idx_df, use_container_width=True, hide_index=True)

        st.markdown("#### Quick University & Alliance Partner Actions")
        cols_u = st.columns(3)
        for i, row_u in enumerate(index_rows):
            with cols_u[i % 3]:
                with st.container(border=True):
                    st.markdown(f"**{row_u['Short Code']}** — {row_u['Calendar Status']}")
                    st.caption(row_u["University"])
                    st.caption(f"🤝 Alliance: `{row_u['Alliance Partner']}`")
                    st.progress(row_u["Alignment Index %"] / 100.0)
                    st.caption(
                        f"Milestones: **{row_u['Extracted Milestones']}** | Next Reminder: **{row_u['Next 5-Working-Day Reminder']}**"
                    )
                    b_u1, b_u2, b_u3 = st.columns(3)
                    if b_u1.button("📅 Schedule", key=f"idx_sched_{i}", use_container_width=True):
                        st.session_state["jump_to_uni"] = row_u["University"]
                        st.session_state.active_stage_idx = 2
                        st.rerun()
                    if b_u2.button("📤 Upload", key=f"idx_up_{i}", use_container_width=True):
                        st.session_state["preset_upload_uni"] = row_u["University"]
                        st.session_state.active_stage_idx = 0
                        st.rerun()
                    if b_u3.button("📧 Nudge AP", key=f"idx_ap_{i}", use_container_width=True):
                        target_b = "July 2026" if effective_batch in ["All", "All Intakes"] else effective_batch
                        _, nudge_msg = send_alliance_partner_schedule_email(
                            university_name=row_u["University"],
                            intake_batch=target_b,
                            trigger_reason="Manual Alliance Partner Schedule Follow-Up (5-Working-Day Cycle Reset)",
                            admin_name=user["name"],
                        )
                        st.success(nudge_msg)
                        st.rerun()


# ============================================================================
# STAGE 3 (idx=2): SCHEDULE & INTERMEDIATE BRIDGE ACTIVITIES (INLINE EDITABLE)
# ============================================================================
elif active_stage == 2:
    st.subheader("Step 3 of 6: Master Schedule & Bridge Activities")
    st.caption("Filter by intake cohort or status, double-click cells to edit Status/Window/Notes inline, or add intermediate Bridge Activities.")

    pill_choice = st.radio(
        "Quick Focus Filter",
        ["All", "⚠️ Action Required / Delayed", "🟠 YTBP / NYP Pending", "🌉 Bridge Activities", "✅ Closed / Verified"],
        horizontal=True,
    )

    view_rows = filtered_activities
    if pill_choice == "⚠️ Action Required / Delayed":
        view_rows = [a for a in view_rows if a["status"] in ["Action Required", "Delayed"]]
    elif pill_choice == "🟠 YTBP / NYP Pending":
        view_rows = [a for a in view_rows if a["status"] in ["YTBP", "NYP"]]
    elif pill_choice == "🌉 Bridge Activities":
        view_rows = [a for a in view_rows if a["category"] == "Bridge / Intermediate Activity"]
    elif pill_choice == "✅ Closed / Verified":
        view_rows = [a for a in view_rows if a["status"] in ["Closed / Verified", "Completed"]]

    if view_rows:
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
                for a in view_rows
            ]
        )
        edited_df = st.data_editor(
            edit_df,
            use_container_width=True,
            hide_index=True,
            disabled=["ID", "University", "Batch", "Program", "Sem", "Department"],
            column_config={
                "Status": st.column_config.SelectboxColumn("Status", options=ALL_STATUS_OPTIONS, required=True),
            },
            key="schedule_inline_editor",
        )
        if st.button("💾 Save Inline Table Edits", type="primary"):
            updates_by_id = {r["ID"]: r for _, r in edited_df.iterrows()}
            updated_cnt = 0
            for act in st.session_state.activities:
                if act["id"] in updates_by_id and can_user_edit_activity(act):
                    row_u = updates_by_id[act["id"]]
                    act["title"] = row_u["Milestone"]
                    act["displayDate"] = row_u["Schedule Window"]
                    act["status"] = row_u["Status"]
                    act["notes"] = row_u["Notes"]
                    updated_cnt += 1
            st.success(f"Saved updates across {updated_cnt} permitted milestone(s)!")
            st.rerun()
    else:
        st.info("No milestones match the selected filter criteria.")

    with st.expander("➕ Plan New Milestone or Intermediate Bridge Activity"):
        with st.form("add_bridge_or_milestone_form"):
            fc1, fc2, fc3 = st.columns(3)
            new_u = fc1.selectbox("University", permitted_uni_names or [u["name"] for u in st.session_state.universities])
            new_b = fc2.selectbox("Admission Batch", ["July 2026", "Jan 2027", "Jan 2026", "July 2025"])
            new_p = fc3.text_input("Program", value="MBA")

            fc4, fc5, fc6 = st.columns(3)
            new_sem = fc4.selectbox("Semester", ["Sem 1", "Sem 2", "Sem 3", "Sem 4", "Sem 5", "Sem 6"])
            allowed_d_opts = perms["allowed_departments"] if perms["allowed_departments"] else ["LMS Operations"]
            new_d = fc5.selectbox("Lead Department", allowed_d_opts)
            new_cat = fc6.selectbox("Category", CATEGORIES, index=3)

            new_title = st.text_input("Activity Title*", placeholder="e.g., Bridge Activity: Provisional LMS Orientation")
            fc7, fc8, fc9 = st.columns(3)
            new_start = fc7.date_input("Start Date", value=date(2027, 2, 1))
            new_end = fc8.date_input("Target End Date", value=date(2027, 2, 15))
            new_stat = fc9.selectbox("Initial Status", ALL_STATUS_OPTIONS, index=1)
            new_notes = st.text_input("Operational Notes", placeholder="Context or SLA notes...")

            if st.form_submit_button("Add Activity to Master Schedule", type="primary"):
                if new_title.strip() and user["role"] != "AUDITOR":
                    st.session_state.activities.insert(
                        0,
                        {
                            "id": f"act-{int(datetime.now().timestamp())}",
                            "university": new_u,
                            "admissionBatch": new_b,
                            "academicSession": f"{new_b} Session",
                            "program": new_p.strip() or "MBA",
                            "specialization": "General",
                            "semester": new_sem,
                            "department": new_d,
                            "category": new_cat,
                            "title": new_title.strip(),
                            "startDate": new_start.isoformat(),
                            "endDate": new_end.isoformat(),
                            "displayDate": f"{new_start.strftime('%d %b %Y')} – {new_end.strftime('%d %b %Y')}",
                            "status": new_stat,
                            "owner": f"{new_d} Manager",
                            "notes": new_notes.strip(),
                            "deptPlans": [],
                            "closureProof": None,
                        },
                    )
                    st.success("Added new activity to schedule!")
                    st.rerun()


# ============================================================================
# STAGE 4 (idx=3): SEQUENTIAL DEPARTMENT WORKBOARDS (LMS -> SESSION -> EXAM)
# ============================================================================
elif active_stage == 3:
    st.subheader("Step 4 of 6: Role-Locked Execution & Manager Deadline Commitment (LMS → Session → Exam)")
    st.caption(
        "Strict Task Isolation: Each department manager can ONLY update their own assigned tasks. "
        "Commit your completion deadline or mark a task completed to automatically notify the Admin."
    )

    dept_stages = [
        ("LMS Operations", "Stage 1: LMS Setup & Content", "LMS Manager"),
        ("Online Session Dept", "Stage 2: Live Classes & PCP", "Online Session Manager"),
        ("Exam Department", "Stage 3: CIA & Final Exams", "Exam Manager"),
    ]
    cols_dept = st.columns(3)
    for idx_d, (d_name, d_step_title, owner_role_lbl) in enumerate(dept_stages):
        with cols_dept[idx_d]:
            st.markdown(f"#### {d_step_title}")
            recips_preview = get_dynamic_recipients_for_dept(d_name)
            st.caption(f"Owner: **{owner_role_lbl}** • Notify: `{', '.join(recips_preview) if recips_preview else 'Not set'}`")
            d_acts = [a for a in filtered_activities if a["department"] == d_name]
            if not d_acts:
                st.info("No milestones in current filter.")
            for act in d_acts:
                editable_by_me = can_user_edit_activity(act)
                with st.container(border=True):
                    st.markdown(f"**{act['title']}**")
                    st.caption(f"🏛️ {act['university']} • `{act['admissionBatch']}` • {act['semester']}")
                    st.caption(f"📅 Uni Window: **{act['displayDate']}** (Target: `{act['endDate']}`) | Status: **{act['status']}**")
                    if act.get("managerDeadline"):
                        st.success(f"🗓️ **Manager Committed Deadline:** `{act['managerDeadline']}`")
                    else:
                        st.warning("⏳ **Manager Deadline:** Not yet committed")

                    if act.get("managerRemark"):
                        st.caption(f"💬 Note: {act['managerRemark']}")

                    for dp in act.get("deptPlans", []):
                        st.markdown(f"- `[{dp['status']}]` {dp['task']} *(Due: {dp['dueDate']})*")

                    if editable_by_me:
                        default_dt = date.today()
                        if act.get("managerDeadline"):
                            try:
                                default_dt = date.fromisoformat(act["managerDeadline"])
                            except Exception:
                                pass
                        elif act.get("endDate"):
                            try:
                                default_dt = date.fromisoformat(act["endDate"])
                            except Exception:
                                pass

                        picked_mgr_date = st.date_input(
                            "My Completion Deadline",
                            value=default_dt,
                            key=f"mgr_dt_{act['id']}",
                        )
                        mgr_note_input = st.text_input(
                            "Action Plan / Completion Remark",
                            value=act.get("managerRemark", ""),
                            placeholder="Enter action plan or completion proof note...",
                            key=f"mgr_rem_{act['id']}",
                        )

                        b_m1, b_m2 = st.columns(2)
                        if b_m1.button("📅 Commit Deadline & Notify Admin", key=f"commit_dt_{act['id']}", use_container_width=True):
                            act["managerDeadline"] = picked_mgr_date.isoformat()
                            act["managerRemark"] = mgr_note_input.strip()
                            if act["status"] in ["Planned", "YTBP", "NYP"]:
                                act["status"] = "In Progress"
                            admin_recips = get_dynamic_admin_recipients()
                            ok_adm, adm_msg = send_workflow_notification_email(
                                recipients=admin_recips,
                                subject=f"[Deadline Committed] {d_name} Updated Target Date for {act['university']}",
                                headline=f"{owner_role_lbl} Committed Completion Deadline",
                                body_intro=(
                                    f"<strong>{user['name']}</strong> ({user['roleLabel']}) has updated their committed completion date "
                                    f"to <strong>{act['managerDeadline']}</strong> against the university schedule ({act['displayDate']})."
                                ),
                                task_rows=[act],
                                cta_note="Review the updated manager deadline in the Master Schedule & Department Workboards.",
                            )
                            st.success(f"Deadline `{act['managerDeadline']}` saved! {adm_msg}")
                            st.rerun()

                        if act["status"] not in ["Completed", "Closed / Verified"]:
                            if b_m2.button("✅ Mark Completed & Notify Admin", key=f"dept_done_{act['id']}", type="primary", use_container_width=True):
                                if not act.get("managerDeadline"):
                                    act["managerDeadline"] = picked_mgr_date.isoformat()
                                act["managerRemark"] = mgr_note_input.strip() or f"Completed by {user['name']} on {date.today().isoformat()}"
                                act["status"] = "Completed"
                                act["completedBy"] = f"{user['name']} ({user['roleLabel']})"
                                act["completedAt"] = datetime.now().strftime("%Y-%m-%d %I:%M %p")
                                admin_recips = get_dynamic_admin_recipients()
                                ok_adm, adm_msg = send_workflow_notification_email(
                                    recipients=admin_recips,
                                    subject=f"[Task Completed] {act['title']} — {act['university']}",
                                    headline=f"Task Completed by {user['roleLabel']}",
                                    body_intro=(
                                        f"<strong>{user['name']}</strong> ({user['roleLabel']}) has marked the following "
                                        f"<strong>{d_name}</strong> task as <strong>Completed</strong> on <strong>{act['completedAt']}</strong>."
                                    ),
                                    task_rows=[act],
                                    cta_note="Verify completion and perform HOD / Final Session Closure in Step 5.",
                                )
                                st.success(f"Task marked Completed & Admin notified! {adm_msg}")
                                st.rerun()
                    else:
                        st.caption(f"🔒 Locked: Only **{owner_role_lbl}** can update this task.")


# ============================================================================
# STAGE 5 (idx=4): HOD OUTCOME DATE EXTRACTION & SEMESTER CLOSURE
# ============================================================================
elif active_stage == 4:
    st.subheader("Step 5 of 6: HOD Outcome Date Extraction & SLA Classification")
    st.caption("Enter HOD outcome remarks or completion dates (e.g., 'Result declared on 12/06/2027') to auto-classify as In Advance, On Time, or Delayed.")

    if not filtered_activities:
        st.info("No activities available under the current filter.")
    else:
        act_map = {
            f"[{a['admissionBatch']}] {a['university']} — {a['title']} ({a['status']})": a
            for a in filtered_activities
        }
        chosen_lbl = st.selectbox("Select Milestone to Record HOD Outcome", list(act_map.keys()))
        target_act = act_map[chosen_lbl]

        st.info(
            f"**Target Window:** {target_act['displayDate']} | **Target Deadline:** `{target_act['endDate']}` | **Lead Dept:** {target_act['department']}"
        )

        if not can_user_edit_activity(target_act):
            st.warning(f"🔒 Your role (**{user['roleLabel']}**) has read-only access to **{target_act['department']}** milestones.")
        else:
            with st.form("hod_outcome_form"):
                outcome_txt = st.text_input(
                    "HOD Outcome Declaration / Completion Date*",
                    value=(target_act.get("closureProof") or {}).get(
                        "outcomeStatement",
                        f"Completed / Result declared on {target_act['endDate']}",
                    ),
                )
                proof_url = st.text_input(
                    "Google Sheet / Conduction Proof URL",
                    value=(target_act.get("closureProof") or {}).get(
                        "sourceUrl",
                        "https://docs.google.com/spreadsheets/d/outcome-verification-log",
                    ),
                )
                hc1, hc2, hc3 = st.columns(3)
                p_cnt = hc1.text_input("Planned Count", value="16")
                c_cnt = hc2.text_input("Conducted Count", value="16")
                att_pct = hc3.text_input("Completion / Attendance %", value="94%")

                if st.form_submit_button("🔍 Extract Outcome Date & Close Milestone", type="primary"):
                    parsed_res = parse_outcome_date_and_variance(outcome_txt, target_act["endDate"])
                    timeliness = parsed_res["timeliness"] if parsed_res else "On Time"
                    actual_dt_lbl = parsed_res["formattedDate"] if parsed_res else date.today().strftime("%d %b %Y")
                    var_lbl = parsed_res["varianceLabel"] if parsed_res else "Verified on target window"

                    target_act["status"] = "Delayed" if timeliness == "Delayed" else "Closed / Verified"
                    target_act["closureProof"] = {
                        "outcomeStatement": outcome_txt,
                        "sourceUrl": proof_url,
                        "actualCompletionDate": actual_dt_lbl,
                        "timeliness": timeliness,
                        "varianceLabel": var_lbl,
                        "plannedCount": p_cnt,
                        "conductedCount": c_cnt,
                        "attendanceOrCompletionPct": att_pct,
                        "verifiedBy": f"{user['name']} ({user['roleLabel']})",
                    }
                    st.success(
                        f"Extracted Date: **{actual_dt_lbl}** → Classified as **{timeliness}** ({var_lbl})!"
                    )
                    st.rerun()

    st.markdown("#### Reconciled HOD Outcomes Summary")
    closed_rows = [
        {
            "University": a["university"],
            "Batch": a["admissionBatch"],
            "Department": a["department"],
            "Milestone": a["title"],
            "Target End": a["endDate"],
            "Actual Date": a["closureProof"]["actualCompletionDate"],
            "SLA Timeliness": a["closureProof"]["timeliness"],
            "Variance": a["closureProof"]["varianceLabel"],
        }
        for a in filtered_activities
        if a.get("closureProof")
    ]
    if closed_rows:
        st.dataframe(pd.DataFrame(closed_rows), use_container_width=True, hide_index=True)
    else:
        st.caption("No HOD outcome dates recorded yet for the selected filter.")


# ============================================================================
# STAGE 6 (idx=5): CENTRAL DEPOSITORY & GOVERNANCE REPORT EXPORTS
# ============================================================================
elif active_stage == 5:
    st.subheader("Step 6 of 6: Central Depository & Governance Report Exports")
    st.caption("Unified repository of uploaded academic calendars and downloadable CSV/HTML audit reports.")

    export_df = pd.DataFrame(
        [
            {
                "University": a["university"],
                "Admission Batch": a["admissionBatch"],
                "Academic Session": a["academicSession"],
                "Program": a["program"],
                "Semester": a["semester"],
                "Department": a["department"],
                "Category": a["category"],
                "Milestone": a["title"],
                "Schedule Window": a["displayDate"],
                "Target End Date": a["endDate"],
                "Status": a["status"],
                "HOD Actual Date": (a.get("closureProof") or {}).get("actualCompletionDate", "Pending"),
                "SLA Timeliness": (a.get("closureProof") or {}).get("timeliness", "Pending"),
            }
            for a in filtered_activities
        ]
    )

    exp_c1, exp_c2 = st.columns(2)
    exp_c1.download_button(
        "📥 Download Master Schedule & SLA Report (CSV)",
        data=export_df.to_csv(index=False).encode("utf-8"),
        file_name=f"Academic_Command_Report_{date.today().isoformat()}.csv",
        mime="text/csv",
        type="primary",
        use_container_width=True,
    )
    html_report = (
        f"<html><body style='font-family:sans-serif;padding:24px;'>"
        f"<h2>Multi-University Academic Governance Report</h2>"
        f"<p>Generated by {user['name']} ({user['roleLabel']}) on {datetime.now().strftime('%Y-%m-%d %H:%M')}</p>"
        f"{export_df.to_html(index=False)}</body></html>"
    )
    exp_c2.download_button(
        "📄 Download Executive Audit Summary (HTML)",
        data=html_report.encode("utf-8"),
        file_name=f"Governance_Audit_{date.today().isoformat()}.html",
        mime="text/html",
        use_container_width=True,
    )

    st.markdown("#### Archived Calendar Files in Central Depository")
    dep_matches = []
    for dep in st.session_state.depository:
        if "ALL" not in allowed_unis and dep["university"] not in allowed_unis:
            continue
        if sel_uni != "All" and dep["university"] != sel_uni:
            continue
        if sel_batch != "All" and sel_batch not in dep.get("admissionBatch", ""):
            continue
        if search_q.strip():
            q = search_q.lower()
            if q not in dep["fileName"].lower() and q not in dep["university"].lower():
                continue
        dep_matches.append(dep)

    if not dep_matches:
        st.info("No archived calendar files match the active top filters.")
    else:
        for dep in dep_matches:
            with st.container(border=True):
                st.markdown(f"📁 **{dep['fileName']}** — `{dep['sourceType']}` • **{dep['status']}**")
                st.caption(
                    f"🏛️ {dep['university']} | Batch: **{dep['admissionBatch']}** | Milestones: **{dep['extractedCount']}** | Uploaded: {dep['uploadedAt']} by {dep['uploadedBy']}"
                )


# ============================================================================
# STAGE 7 (idx=6): USER CREDENTIALS, ACCESS RIGHTS & SMTP / SSO SECRETS
# ============================================================================
elif active_stage == 6:
    st.subheader("🔐 User Credentials, Dynamic Email Notification Rules & SMTP Settings")
    if not perms["can_manage_users"]:
        st.warning(
            f"🔒 Only **Admin Portal Managers** can modify team access rights or notification recipient rules. You are signed in as **{user['roleLabel']}**."
        )
    else:
        users_df = pd.DataFrame(
            [
                {
                    "Name": u["name"],
                    "Email": u["email"],
                    "Mobile": u.get("mobile", ""),
                    "Role": ROLE_PERMISSIONS[u["role"]]["label"],
                    "Universities": ", ".join(u.get("allowed_universities", ["ALL"])),
                    "SSO": u.get("sso_enabled", True),
                    "Active": u.get("active", True),
                }
                for u in st.session_state.authorized_users
            ]
        )
        st.dataframe(users_df, use_container_width=True, hide_index=True)

        st.markdown("#### 📬 Dynamic Notification Recipient Rules (Admin-Defined)")
        st.caption(
            "Define exactly who receives email notifications when a calendar is uploaded (per department) and who receives Admin alerts when a manager commits a deadline or completes a task."
        )
        with st.form("dynamic_notification_rules_form"):
            nr1, nr2 = st.columns(2)
            lms_emails_str = nr1.text_input(
                "LMS Operations Primary Recipients (To)",
                value=", ".join(st.session_state.notification_rules.get("LMS Operations", [])),
            )
            lms_cc_str = nr2.text_input(
                "LMS Reporting Manager CC",
                value=", ".join(st.session_state.notification_cc_rules.get("LMS Operations", [])),
                placeholder="reporting.lms@domain.com",
            )

            nr3, nr4 = st.columns(2)
            sess_emails_str = nr3.text_input(
                "Online Session Dept Primary Recipients (To)",
                value=", ".join(st.session_state.notification_rules.get("Online Session Dept", [])),
            )
            sess_cc_str = nr4.text_input(
                "Online Session Reporting Manager CC",
                value=", ".join(st.session_state.notification_cc_rules.get("Online Session Dept", [])),
                placeholder="reporting.session@domain.com",
            )

            nr5, nr6 = st.columns(2)
            exam_emails_str = nr5.text_input(
                "Exam Department Primary Recipients (To)",
                value=", ".join(st.session_state.notification_rules.get("Exam Department", [])),
            )
            exam_cc_str = nr6.text_input(
                "Exam Department Reporting Manager CC",
                value=", ".join(st.session_state.notification_cc_rules.get("Exam Department", [])),
                placeholder="reporting.exam@domain.com",
            )

            nr7, nr8 = st.columns(2)
            audit_emails_str = nr7.text_input(
                "Academic Audit Primary Recipients (To)",
                value=", ".join(st.session_state.notification_rules.get("Academic Audit", [])),
            )
            audit_cc_str = nr8.text_input(
                "Academic Audit Reporting Manager CC",
                value=", ".join(st.session_state.notification_cc_rules.get("Academic Audit", [])),
                placeholder="reporting.audit@domain.com",
            )

            nr9, nr10 = st.columns(2)
            admin_emails_str = nr9.text_input(
                "Admin Escalation & Completion Alert Recipients (To)",
                value=", ".join(st.session_state.notification_rules.get("ADMIN_UPDATES", [])),
            )
            ap_cc_str = nr10.text_input(
                "Alliance Partner Reporting Manager CC",
                value=", ".join(st.session_state.notification_cc_rules.get("ALLIANCE_PARTNER", [])),
                placeholder="alliance.head@domain.com",
            )

            if st.form_submit_button("💾 Save Primary & Reporting Manager CC Rules", type="primary"):
                def _split_emails(raw_s):
                    return [e.strip().lower() for e in raw_s.split(",") if e.strip()]

                st.session_state.notification_rules = {
                    "LMS Operations": _split_emails(lms_emails_str),
                    "Online Session Dept": _split_emails(sess_emails_str),
                    "Exam Department": _split_emails(exam_emails_str),
                    "Academic Audit": _split_emails(audit_emails_str),
                    "ADMIN_UPDATES": _split_emails(admin_emails_str),
                }
                st.session_state.notification_cc_rules = {
                    "LMS Operations": _split_emails(lms_cc_str),
                    "Online Session Dept": _split_emails(sess_cc_str),
                    "Exam Department": _split_emails(exam_cc_str),
                    "Academic Audit": _split_emails(audit_cc_str),
                    "ALLIANCE_PARTNER": _split_emails(ap_cc_str),
                    "ADMIN_UPDATES": [],
                }
                st.success("Primary recipients and Reporting Manager CC rules updated!")
                st.rerun()

        st.markdown("#### 🤝 University Alliance Partners Assignment (5-Working-Day Reminder Cadence)")
        st.caption(
            "Assign University Alliance Partner email IDs for each partner university. "
            "After a calendar upload, the system notifies the assigned Alliance Partner; if a schedule is not updated yet, "
            "an automated reminder triggers every 5 working days until updated."
        )
        with st.form("alliance_partner_assignment_form"):
            default_ap_str = st.text_input(
                "Default / Fallback Alliance Partner Email(s) (comma-separated)",
                value=", ".join(st.session_state.alliance_partners.get("DEFAULT_ALLIANCE", [])),
            )
            updated_ap_inputs = {}
            ap_cols = st.columns(2)
            for idx_u, u_obj in enumerate(st.session_state.universities):
                u_nm = u_obj["name"]
                curr_list = st.session_state.alliance_partners.get(u_nm, [])
                updated_ap_inputs[u_nm] = ap_cols[idx_u % 2].text_input(
                    f"{u_obj['shortName']} ({u_nm[:34]}...)" if len(u_nm) > 34 else f"{u_obj['shortName']} — {u_nm}",
                    value=", ".join(curr_list),
                    placeholder="alliance.partner@domain.com",
                    key=f"ap_input_{u_obj['id']}",
                )
            if st.form_submit_button("💾 Save University Alliance Partner Assignments", type="primary"):
                def _clean_ap(raw_val):
                    return [e.strip().lower() for e in raw_val.split(",") if e.strip() and "@" in e]

                new_ap_map = {"DEFAULT_ALLIANCE": _clean_ap(default_ap_str)}
                for u_nm, raw_v in updated_ap_inputs.items():
                    new_ap_map[u_nm] = _clean_ap(raw_v)
                    for t_k, t_rec in st.session_state.alliance_reminder_tracker.items():
                        if t_rec["university"] == u_nm:
                            t_rec["allianceEmails"] = ", ".join(new_ap_map[u_nm] or new_ap_map["DEFAULT_ALLIANCE"])
                st.session_state.alliance_partners = new_ap_map
                st.success("University Alliance Partner email assignments saved!")
                st.rerun()

        if st.session_state.email_dispatch_logs:
            with st.expander(f"📨 Workflow Email Dispatch Audit Log ({len(st.session_state.email_dispatch_logs)})", expanded=True):
                st.dataframe(pd.DataFrame(st.session_state.email_dispatch_logs), use_container_width=True, hide_index=True)

        with st.expander("➕ Add / Authorize New Team Member"):
            with st.form("add_authorized_user_form"):
                uc1, uc2, uc3 = st.columns(3)
                nu_name = uc1.text_input("Full Name*", placeholder="e.g., Priya Menon")
                nu_email = uc2.text_input("Institutional Email ID*", placeholder="priya@yourdomain.com")
                nu_mobile = uc3.text_input("Mobile Number (Optional)", placeholder="+9198XXXXXXXX")

                uc4, uc5 = st.columns(2)
                nu_role = uc4.selectbox(
                    "Assigned Role",
                    list(ROLE_PERMISSIONS.keys()),
                    format_func=lambda r: ROLE_PERMISSIONS[r]["label"],
                )
                nu_unis = uc5.multiselect(
                    "Allowed Universities (leave empty for ALL)",
                    [u["name"] for u in st.session_state.universities],
                )
                if st.form_submit_button("Authorize User", type="primary"):
                    if nu_name.strip() and nu_email.strip():
                        st.session_state.authorized_users.append(
                            {
                                "id": f"usr-{int(datetime.now().timestamp())}",
                                "name": nu_name.strip(),
                                "email": nu_email.strip().lower(),
                                "mobile": nu_mobile.strip(),
                                "role": nu_role,
                                "allowed_universities": nu_unis if nu_unis else ["ALL"],
                                "sso_enabled": True,
                                "active": True,
                                "source": "Session Admin",
                            }
                        )
                        st.success(f"Authorized {nu_email.strip().lower()}! Copy updated Secrets below to persist.")
                        st.rerun()

        st.markdown("#### 📧 Email OTP Diagnostics & Live SMTP Test")
        active_smtp = get_smtp_configuration()
        if active_smtp:
            st.success(
                f"✅ **SMTP Connected:** `{active_smtp['host']}:{active_smtp['port']}` | Sender: `{active_smtp['from_email']}`"
            )
            if st.button("📨 Send Test OTP Email to My Logged-In Email", use_container_width=True):
                test_ok, test_msg = dispatch_otp_code(user, "123456")
                if test_ok:
                    st.success(f"✅ Test email delivered to `{user['email']}`! Check your inbox.")
                else:
                    st.error(test_msg)
        else:
            st.warning(
                "⚠️ **Email OTP is currently in Sandbox Mode** because `[smtp]` is not yet configured in Streamlit Cloud **Settings → Secrets**. Follow the 3 steps below to activate real email OTP delivery:"
            )
            st.markdown(
                "1. Open your Google Account → **Security → 2-Step Verification → App passwords** and create a 16-character App Password.\n"
                "2. Open your Streamlit Cloud app (**Settings → Secrets**) and paste the `[smtp]` block below with your Gmail address and 16-character App Password.\n"
                "3. Click **Save** — every OTP login will immediately send a real 6-digit email to the user's inbox."
            )

        st.divider()
        st.markdown("#### 🔐 Streamlit Cloud `Secrets` Configuration (Google SSO + Drive/Sheets + Whitelisted Emails)")
        st.info(
            "Copy the generated **`secrets.toml`** snippet below into your Streamlit Cloud app (**Settings → Secrets**) so your team's email IDs, roles, and Google SSO (with Google Drive & Google Sheets read scopes) persist across every reboot."
        )

        user_toml_blocks = []
        for u in st.session_state.authorized_users:
            unis_str = ", ".join([f'"{x}"' for x in u.get("allowed_universities", ["ALL"])])
            user_toml_blocks.append(
                f'[[authorized_users]]\n'
                f'name = "{u["name"]}"\n'
                f'email = "{u["email"]}"\n'
                f'mobile = "{u.get("mobile", "")}"\n'
                f'role = "{u["role"]}"\n'
                f'allowed_universities = [{unis_str}]\n'
                f'sso_enabled = {"true" if u.get("sso_enabled", True) else "false"}\n'
                f'active = {"true" if u.get("active", True) else "false"}'
            )

        generated_secrets_toml = (
            "# 1. Google SSO + Google Drive & Sheets OAuth Configuration\n"
            "[auth]\n"
            'redirect_uri = "https://university-academic-command-ad99.streamlit.app/oauth2callback"\n'
            'cookie_secret = "REPLACE_WITH_A_RANDOM_32_CHAR_SECRET_KEY"\n'
            'client_id = "YOUR_GOOGLE_OAUTH_CLIENT_ID.apps.googleusercontent.com"\n'
            'client_secret = "YOUR_GOOGLE_OAUTH_CLIENT_SECRET"\n'
            'server_metadata_url = "https://accounts.google.com/.well-known/openid-configuration"\n'
            'client_kwargs = { scope = "openid email profile https://www.googleapis.com/auth/drive.readonly https://www.googleapis.com/auth/spreadsheets.readonly" }\n\n'
            "# 2. Optional SMTP Settings for Live Email OTP Delivery\n"
            "[smtp]\n"
            'host = "smtp.gmail.com"\n'
            "port = 587\n"
            'username = "your-sender-email@gmail.com"\n'
            'password = "your-16-char-google-app-password"\n'
            'from_email = "your-sender-email@gmail.com"\n\n'
            "# 3. Whitelisted Team Email IDs & Department Access Rights\n"
            + "\n\n".join(user_toml_blocks)
        )
        st.code(generated_secrets_toml, language="toml")


# ============================================================================
# BOTTOM PREV / NEXT STAGE NAVIGATION BAR (AVAILABLE ON EVERY MODULE PAGE)
# ============================================================================
st.divider()
stage_labels_lookup = {idx: lbl for idx, lbl in STAGE_NAV_ITEMS}
total_stages = len(STAGE_NAV_ITEMS)
nav_prev_col, nav_mid_col, nav_next_col = st.columns([1.2, 2.2, 1.2])

with nav_prev_col:
    if active_stage > 0:
        prev_label = stage_labels_lookup[active_stage - 1]
        if st.button(f"⬅️ Back: {prev_label}", key=f"bottom_prev_{active_stage}", use_container_width=True):
            st.session_state.active_stage_idx = active_stage - 1
            st.rerun()

with nav_mid_col:
    st.markdown(
        f"<div class='footer-nav-status'>"
        f"Current Module: <strong>{stage_labels_lookup[active_stage]}</strong> ({active_stage + 1} of {total_stages})"
        f"</div>",
        unsafe_allow_html=True,
    )

with nav_next_col:
    if active_stage < total_stages - 1:
        next_label = stage_labels_lookup[active_stage + 1]
        if st.button(f"Next: {next_label} ➡️", key=f"bottom_next_{active_stage}", type="primary", use_container_width=True):
            st.session_state.active_stage_idx = active_stage + 1
            st.rerun()