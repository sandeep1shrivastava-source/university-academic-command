"""
Multi-University Academic Command & Depository Portal (Streamlit Python Edition)
---------------------------------------------------------------------------------
Features:
1. Institutional SSO & 6-Digit OTP Login Gateway with Role-Based Access Control (RBAC):
   - Admin Portal Manager, LMS Manager, Online Session Manager, Exam Manager, Academic Auditor
2. Sequential Operational Workflow:
   - Step 1: Calendar Upload & Auto-Extraction (Local PDF/DOCX/CSV/TXT/ZIP or Google Drive Link + Inline New University Onboarding)
   - Step 2: Multi-University Command Center & Cross-University Overlap/Clash Radar
   - Step 3: Unified Schedule & Intermediate Bridge Activities (supports YTBP & NYP statuses)
   - Step 4: Sequential Department Execution Workboards (LMS Operations -> Online Session Dept -> Exam Department)
   - Step 5: HOD Outcome Date Extraction (In Advance / On Time / Delayed) & Semester Session Closure
   - Step 6: Central Depository & Linked Activity Reports Vault (CSV & HTML Governance Report Exports)
"""

import io
import os
import re
import random
import smtplib
from demo_guards import confirm_destructive_action, render_demo_sidebar
from email.message import EmailMessage
from datetime import datetime, date, timedelta
import pandas as pd
import requests
import streamlit as st

# Optional PDF / DOCX parsers if installed in environment
try:
    from pypdf import PdfReader
except ImportError:
    PdfReader = None

try:
    import docx
except ImportError:
    docx = None

# ============================================================================
# PAGE CONFIG & CLEAN STYLING
# ============================================================================
st.set_page_config(
    page_title="Multi-University Academic Command & Depository",
    page_icon="🎓",
    layout="wide",
    initial_sidebar_state="expanded",
)
render_demo_sidebar()

st.markdown(
    """
    <style>
        .main-header {
            background: linear-gradient(90deg, #0f172a 0%, #1e1b4b 100%);
            color: #ffffff;
            padding: 1.1rem 1.5rem;
            border-radius: 14px;
            margin-bottom: 1rem;
        }
        .main-header h2 {
            margin: 0;
            font-size: 1.35rem;
            color: #ffffff;
        }
        .main-header p {
            margin: 0.25rem 0 0 0;
            font-size: 0.82rem;
            color: #cbd5e1;
        }
        .badge-advance { background:#dcfce7; color:#166534; padding:2px 8px; border-radius:999px; font-weight:700; font-size:0.75rem; }
        .badge-ontime  { background:#ccfbf1; color:#115e59; padding:2px 8px; border-radius:999px; font-weight:700; font-size:0.75rem; }
        .badge-delayed { background:#ffe4e6; color:#9f1239; padding:2px 8px; border-radius:999px; font-weight:700; font-size:0.75rem; }
        .card-box {
            background: #ffffff;
            border: 1px solid #e2e8f0;
            border-radius: 12px;
            padding: 1rem;
            margin-bottom: 0.75rem;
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
        "allowed_departments": ["Admin Portal", "LMS Operations", "Online Session Dept", "Exam Department"],
        "description": "Full access across all universities, calendar ingestion, onboarding & all departments.",
    },
    "LMS_MANAGER": {
        "label": "LMS Manager",
        "can_upload_calendar": False,
        "can_add_university": False,
        "can_edit_all_depts": False,
        "can_approve_reports": False,
        "allowed_departments": ["LMS Operations"],
        "description": "Manages 48-hr LMS access SLAs, self-learning content upload & assignment portals.",
    },
    "SESSION_MANAGER": {
        "label": "Online Session Manager",
        "can_upload_calendar": False,
        "can_add_university": False,
        "can_edit_all_depts": False,
        "can_approve_reports": False,
        "allowed_departments": ["Online Session Dept"],
        "description": "Plans PCP live sessions, orientation webinars, faculty rostering & discussion forums.",
    },
    "EXAM_MANAGER": {
        "label": "Exam Manager",
        "can_upload_calendar": False,
        "can_add_university": False,
        "can_edit_all_depts": False,
        "can_approve_reports": True,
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

# Ensure Admin Portal Manager also carries explicit user-management & closure flags
ROLE_PERMISSIONS["ADMIN_PORTAL_MANAGER"]["can_manage_users"] = True
ROLE_PERMISSIONS["LMS_MANAGER"]["can_manage_users"] = False
ROLE_PERMISSIONS["SESSION_MANAGER"]["can_manage_users"] = False
ROLE_PERMISSIONS["EXAM_MANAGER"]["can_manage_users"] = False


def get_initial_users():
    """
    Loads authorized users from Streamlit Secrets ([authorized_users]) if configured,
    merged with default fallback directory so you can manage access via st.secrets or UI.
    """
    secret_users = []
    try:
        raw_secret_users = st.secrets.get("authorized_users", None)
        if raw_secret_users:
            for idx, item in enumerate(raw_secret_users):
                email_val = str(item.get("email", "")).strip().lower()
                if not email_val:
                    continue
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


def fetch_public_google_sheet_or_doc(url: str) -> tuple[bool, str]:
    """
    Fetches live CSV/text content from a Google Sheet or Google Doc link when shared
    or authorized via Google SSO, falling back gracefully if private.
    """
    clean_url = (url or "").strip()
    if not clean_url:
        return False, ""
    try:
        # Convert Google Sheets /edit URL to /export?format=csv
        sheet_match = re.search(r"docs\.google\.com/spreadsheets/d/([a-zA-Z0-9-_]+)", clean_url)
        if sheet_match:
            file_id = sheet_match.group(1)
            export_url = f"https://docs.google.com/spreadsheets/d/{file_id}/export?format=csv"
            resp = requests.get(export_url, timeout=8)
            if resp.status_code == 200 and "<html" not in resp.text[:200].lower():
                return True, resp.text

        # Convert Google Docs /edit URL to /export?format=txt
        doc_match = re.search(r"docs\.google\.com/document/d/([a-zA-Z0-9-_]+)", clean_url)
        if doc_match:
            file_id = doc_match.group(1)
            export_url = f"https://docs.google.com/document/d/{file_id}/export?format=txt"
            resp = requests.get(export_url, timeout=8)
            if resp.status_code == 200 and "<html" not in resp.text[:200].lower():
                return True, resp.text
    except Exception:
        pass
    return False, ""


def find_authorized_user(identifier: str):
    """Look up an active user in the credential directory by email or mobile number."""
    clean = (identifier or "").strip().lower()
    digits = re.sub(r"\D", "", clean)
    for u in st.session_state.authorized_users:
        if not u.get("active", True):
            continue
        if u["email"].lower() == clean:
            return u
        u_digits = re.sub(r"\D", "", u.get("mobile", ""))
        if digits and u_digits and (u_digits == digits or u_digits.endswith(digits[-10:])):
            return u
    return None


def dispatch_otp_code(user_record: dict, otp_code: str) -> tuple[bool, str]:
    """
    Sends a real 6-digit OTP email if SMTP settings are configured in st.secrets['smtp'].
    Otherwise returns (False, 'sandbox') so the portal shows a secure verification preview code.
    """
    if st.session_state.get("dry_run_mode", True):
        return False, "Dry-Run Mode active (Toggle off in sidebar to send live SMTP OTP)"
    try:
        smtp_cfg = st.secrets.get("smtp", None)
        if smtp_cfg and smtp_cfg.get("host") and smtp_cfg.get("username") and smtp_cfg.get("password"):
            msg = EmailMessage()
            msg["Subject"] = f"Your Academic Command Portal OTP: {otp_code}"
            msg["From"] = smtp_cfg.get("from_email", smtp_cfg["username"])
            msg["To"] = user_record["email"]
            msg.set_content(
                f"Hello {user_record['name']},\n\n"
                f"Your one-time verification code (OTP) to access the Multi-University Academic Command Portal "
                f"as {ROLE_PERMISSIONS[user_record['role']]['label']} is: {otp_code}\n\n"
                f"This code expires in 5 minutes.\n"
            )
            with smtplib.SMTP(smtp_cfg["host"], int(smtp_cfg.get("port", 587)), timeout=10) as server:
                server.starttls()
                server.login(smtp_cfg["username"], smtp_cfg["password"])
                server.send_message(msg)
            return True, f"Live 6-digit OTP emailed to {user_record['email']}"
    except Exception as exc:
        return False, f"SMTP fallback active ({exc})"
    return False, "Sandbox OTP mode (Configure [smtp] in Streamlit Secrets for live email delivery)"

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
# INITIAL SEED DATA (UNIVERSITIES, ACTIVITIES, DEPOSITORY)
# ============================================================================
def get_initial_universities():
    return [
        {
            "id": "dypu",
            "name": "D.Y. Patil Deemed to be University, Navi Mumbai",
            "shortName": "DYPU Online",
            "location": "Navi Mumbai, Maharashtra",
            "accreditation": "NAAC A++ | UGC-DEB Entitled",
            "programs": ["MBA", "MCA", "BBA", "BCA"],
            "specializations": ["General", "Finance", "Marketing", "Human Resource", "Data Science", "IT & Systems"],
        },
        {
            "id": "svu",
            "name": "Sri Venkateswara University (CDOE), Tirupati",
            "shortName": "SVU CDOE",
            "location": "Tirupati, Andhra Pradesh",
            "accreditation": "NAAC A+ (3.31) | UGC-DEB Recognised",
            "programs": ["M.Com", "M.A. English", "M.A. Economics", "M.Sc. Mathematics", "MBA"],
            "specializations": ["General", "Accounting & Taxation", "Literature", "Applied Economics", "Pure Mathematics"],
        },
        {
            "id": "kuk",
            "name": "Kurukshetra University (CDOE)",
            "shortName": "KUK Online",
            "location": "Kurukshetra, Haryana",
            "accreditation": "NAAC A++ | UGC-DEB Entitled",
            "programs": ["MBA", "MCA", "M.Com", "BBA", "B.Com"],
            "specializations": ["General", "Financial Management", "International Business", "Computer Applications"],
        },
        {
            "id": "cutn",
            "name": "Central University of Tamil Nadu (CDOE)",
            "shortName": "CUTN CDOE",
            "location": "Thiruvarur, Tamil Nadu",
            "accreditation": "Central University | UGC-DEB Approved",
            "programs": ["MBA", "M.Com", "M.A. English"],
            "specializations": ["General", "Business Analytics", "Commerce"],
        },
        {
            "id": "vistas",
            "name": "VISTAS (Vels Institute of Science, Technology & Advanced Studies)",
            "shortName": "VISTAS Online",
            "location": "Chennai, Tamil Nadu",
            "accreditation": "NAAC A | UGC-DEB Approved",
            "programs": ["MBA", "MCA", "BBA", "BCA", "B.Com"],
            "specializations": ["General", "Logistics & Supply Chain", "Business Analytics", "Finance"],
        },
    ]


def get_initial_activities():
    return [
        # D.Y. Patil University (Jan 2027 - Sem 1)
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
        # D.Y. Patil University (July 2026 - Sem 2)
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
        # Sri Venkateswara University (July 2026 Batch)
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


# ============================================================================
# VIEW 1: CREDENTIAL-BASED OTP & INSTITUTIONAL SSO LOGIN GATEWAY
# ============================================================================
# Check if native Streamlit OIDC st.user is already authenticated via Streamlit Secrets [auth]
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
            <p>Credential-Verified Access Gateway • OTP &amp; Institutional SSO with Role &amp; University Rights Control</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    col_info, col_auth = st.columns([1.05, 1.25], gap="large")
    with col_info:
        st.subheader("Authorized Access & Rights Matrix")
        st.info(
            "Access rights are automatically bound to your **registered email / mobile credentials**:\n\n"
            "- **Admin Portal Manager (`admin@university-ops.edu.in`):** Onboard universities, upload calendars, manage user rights & oversee all departments.\n"
            "- **LMS Manager (`lms.manager@university-ops.edu.in`):** Provision LMS access, manage CIA assignment portals & submit LMS HOD outcomes.\n"
            "- **Online Session Manager (`session.manager@university-ops.edu.in`):** Plan PCP live classes, webinars & submit session conduction proofs.\n"
            "- **Exam Manager (`exam.manager@university-ops.edu.in`):** Manage CIA cutoffs, mock tests, term-end exams & close semester results.\n"
            "- **Academic Auditor (`auditor@university-ops.edu.in`):** Read-only governance audit & report exports."
        )
        with st.expander("📋 View Registered Test Credentials (Click to Copy)"):
            cred_df = pd.DataFrame(
                [
                    {
                        "Name": u["name"],
                        "Email": u["email"],
                        "Mobile": u["mobile"],
                        "Assigned Role": ROLE_PERMISSIONS[u["role"]]["label"],
                    }
                    for u in st.session_state.authorized_users
                    if u.get("active", True)
                ]
            )
            st.dataframe(cred_df, use_container_width=True, hide_index=True)

    with col_auth:
        st.subheader("Sign In with Your Institutional Credentials")
        auth_method = st.radio(
            "Select Authentication Method",
            ["Email / Mobile 6-Digit OTP", "Institutional SSO (Google / Microsoft Entra)"],
            horizontal=True,
        )

        if auth_method == "Email / Mobile 6-Digit OTP":
            identifier = st.text_input(
                "Registered Email ID or Mobile Number",
                value="admin@university-ops.edu.in",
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
                if challenge["sent_live"]:
                    st.success(f"✅ {challenge['status_msg']} (Role: **{role_lbl}**)")
                else:
                    st.info(
                        f"🔐 **Verified Credential:** {u_rec['name']} (**{role_lbl}**)  \n"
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
                        st.rerun()
                    else:
                        st.error("Invalid OTP code. Please check the 6-digit code and try again.")
                if c_v2.button("Reset", use_container_width=True):
                    st.session_state.otp_challenge = None
                    st.rerun()

        else:
            sso_provider = st.selectbox(
                "Identity Provider",
                ["Google Workspace Institutional SSO (with Drive & Sheets Access)", "Microsoft Entra ID (Azure AD) SSO"],
            )
            has_native_oidc = False
            try:
                if hasattr(st, "secrets") and "auth" in st.secrets and hasattr(st, "login"):
                    has_native_oidc = True
            except Exception:
                has_native_oidc = False

            if has_native_oidc:
                st.success("✅ Live Google OIDC SSO & Drive/Sheets Scope Configured in Streamlit Secrets.")
                if st.button("Sign In with Google SSO", type="primary", use_container_width=True):
                    st.login()
            else:
                st.info(
                    "💡 **Google SSO & Drive/Sheets Ready:** Add your Google OAuth `[auth]` block in Streamlit Cloud **Settings → Secrets** (template available in Tab 7) to enable 1-click Google redirect login, or sign in below using your whitelisted Google email."
                )
                sso_email = st.text_input(
                    "Institutional Google SSO Email Address",
                    value=st.session_state.authorized_users[0]["email"] if st.session_state.authorized_users else "",
                    placeholder="name@yourdomain.com",
                )
                if st.button(f"Authenticate via {sso_provider}", type="primary", use_container_width=True):
                    matched_user = find_authorized_user(sso_email)
                    if not matched_user:
                        st.error(
                            "SSO Authorization Failed: This email ID is not in your whitelisted Secrets / Authorized Directory."
                        )
                    elif not matched_user.get("sso_enabled", True):
                        st.error("SSO login is disabled for this account. Use 6-Digit OTP or contact Admin.")
                    else:
                        st.session_state.current_user = {
                            **matched_user,
                            "roleLabel": ROLE_PERMISSIONS[matched_user["role"]]["label"],
                            "authMethod": sso_provider,
                        }
                        st.rerun()
    st.stop()


# ============================================================================
# VIEW 2: AUTHENTICATED PORTAL WORKSPACE (STRICT CREDENTIAL RIGHTS ENFORCED)
# ============================================================================
user = st.session_state.current_user
perms = ROLE_PERMISSIONS[user["role"]]
allowed_unis = user.get("allowed_universities", ["ALL"])

def can_user_edit_activity(activity_item: dict) -> bool:
    """Enforces credential-bound department & university rights on every mutation."""
    if user["role"] == "AUDITOR":
        return False
    if "ALL" not in allowed_unis and activity_item["university"] not in allowed_unis:
        return False
    if perms["can_edit_all_depts"]:
        return True
    return activity_item["department"] in perms["allowed_departments"]

# --- SIDEBAR: CREDENTIAL BADGE & GLOBAL COHORT FILTERS ---
with st.sidebar:
    st.markdown(f"### 👤 {user['name']}")
    st.success(f"**Role:** {user['roleLabel']}")
    st.caption(f"Email: `{user['email']}`  \nAuth: {user['authMethod']}")
    st.caption(
        f"**Dept Rights:** {', '.join(perms['allowed_departments']) if perms['allowed_departments'] else 'Read-Only Audit'}"
    )
    st.caption(
        f"**University Scope:** {'All Universities' if 'ALL' in allowed_unis else ', '.join(allowed_unis)}"
    )

    if st.button("🚪 Sign Out", use_container_width=True):
        st.session_state.current_user = None
        st.session_state.otp_challenge = None
        try:
            if hasattr(st, "user") and getattr(st.user, "is_logged_in", False) and hasattr(st, "logout"):
                st.logout()
        except Exception:
            pass
        st.rerun()

    st.divider()
    st.markdown("### 🔍 Multi-University Filters")

    permitted_uni_names = [
        u["name"]
        for u in st.session_state.universities
        if "ALL" in allowed_unis or u["name"] in allowed_unis
    ]
    uni_options = (["All"] + permitted_uni_names) if len(permitted_uni_names) > 1 else permitted_uni_names
    sel_uni = st.selectbox("University Scope", uni_options)

    batches = ["All"] + sorted(list({a["admissionBatch"] for a in st.session_state.activities}))
    sel_batch = st.selectbox("Admission Batch", batches)

    sessions = ["All"] + sorted(list({a["academicSession"] for a in st.session_state.activities}))
    sel_session = st.selectbox("Academic Session", sessions)

    depts = ["All", "Admin Portal", "LMS Operations", "Online Session Dept", "Exam Department"]
    sel_dept = st.selectbox("Department", depts)

    programs = ["All"] + sorted(list({a["program"] for a in st.session_state.activities}))
    sel_program = st.selectbox("Program", programs)

    specs = ["All"] + sorted(list({a["specialization"] for a in st.session_state.activities}))
    sel_spec = st.selectbox("Specialization", specs)

    sems = ["All", "Sem 1", "Sem 2", "Sem 3", "Sem 4", "Sem 5", "Sem 6"]
    sel_sem = st.selectbox("Semester", sems)

    sel_status = st.selectbox("Schedule Status", ["All"] + ALL_STATUS_OPTIONS)
# Filter activities (enforcing user's university scope)
filtered_activities = []
for a in st.session_state.activities:
    if "ALL" not in allowed_unis and a["university"] not in allowed_unis:
        continue
    if sel_uni != "All" and a["university"] != sel_uni:
        continue
    if sel_batch != "All" and a["admissionBatch"] != sel_batch:
        continue
    if sel_session != "All" and a["academicSession"] != sel_session:
        continue
    if sel_dept != "All" and a["department"] != sel_dept:
        continue
    if sel_program != "All" and a["program"] != sel_program:
        continue
    if sel_spec != "All" and a["specialization"] != sel_spec:
        continue
    if sel_sem != "All" and a["semester"] != sel_sem:
        continue
    if sel_status != "All" and a["status"] != sel_status:
        continue
    if search_q.strip():
        q = search_q.lower()
        if q not in a["title"].lower() and q not in a["university"].lower() and q not in (a.get("notes") or "").lower():
            continue
    filtered_activities.append(a)

filtered_activities.sort(key=lambda x: x["startDate"])

# Top Header Banner
st.markdown(
    f"""
    <div class="main-header">
        <h2>🎓 Multi-University Academic Command &amp; Depository ({len(st.session_state.universities)} Universities Active)</h2>
        <p>Active Role: <strong>{user['roleLabel']}</strong> &nbsp;|&nbsp; Pipeline: 1. Calendar Upload → 2. Multi-Uni Command → 3. Schedule &amp; Bridge → 4. LMS → Online Session → Exam → 5. HOD Closure → 6. Depository</p>
    </div>
    """,
    unsafe_allow_html=True,
)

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
    f"{sum(1 for a in filtered_activities if a['status'] in ['Closed / Verified', 'Completed'])}/{len(filtered_activities)}",
)
k5.metric("Depository Vault Docs", len(st.session_state.depository))
# Sequential Tabs (including User & Rights Management for Admin Portal Manager)
tab1, tab2, tab3, tab4, tab5, tab6, tab7 = st.tabs(
    [
        "1. Calendar Upload & Extract",
        "2. Multi-University Command",
        "3. Schedule & Bridge Activities",
        "4. LMS → Live Session → Exam",
        "5. HOD Outcome & Closure",
        "6. Central Depository & Reports",
        "7. User & Access Rights",
    ]
)

# ============================================================================
# TAB 1: CALENDAR UPLOAD & AUTO-EXTRACTION + INLINE NEW UNIVERSITY ONBOARDING
# ============================================================================
with tab1:
    st.subheader("Step 1: Academic Calendar Upload & Auto-Extraction")
    if not perms["can_upload_calendar"]:
        st.warning(
            f"🔒 **Permission Restricted:** Your credentials (**{user['roleLabel']}**) do not permit uploading master university calendars or onboarding new universities. Only **Admin Portal Managers** have calendar ingestion rights."
        )
    else:
        col_left, col_right = st.columns([1.1, 1.1], gap="large")
        with col_left:
            uni_choices = ["-- Auto-Detect from Document / Link --"] + [
                u["name"] for u in st.session_state.universities
            ] + ["+ Add New University..."]

            chosen_uni = st.selectbox("Select University (or Add New University)", uni_choices)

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
                            st.success(f"Onboarded '{new_u_name.strip()}'! Select it from the dropdown above.")
                            st.rerun()

            c1, c2 = st.columns(2)
            ext_batch = c1.text_input("Admission Batch", value="July 2026")
            ext_session = c2.text_input("Academic Session", value="July 2026 – June 2027")

            c3, c4, c5 = st.columns(3)
            ext_prog = c3.text_input("Program", value="MBA")
            ext_spec = c4.text_input("Specialization", value="General")
            ext_sem = c5.selectbox("Semester", ["Sem 1", "Sem 2", "Sem 3", "Sem 4", "Sem 5", "Sem 6"])

            source_mode = st.radio("Calendar Source", ["Upload Calendar File", "Google Drive Link"], horizontal=True)
            uploaded_cal_file = None
            gdrive_url = ""

            if source_mode == "Upload Calendar File":
                uploaded_cal_file = st.file_uploader(
                    "Upload University Calendar (.pdf, .docx, .csv, .txt)",
                    type=["pdf", "docx", "csv", "txt"],
                )
            else:
                gdrive_url = st.text_input(
                    "Google Drive File or Shared Folder URL",
                    placeholder="https://drive.google.com/drive/folders/...",
                )

            sample_btn = st.button("Load Sample KUK Calendar Text")
            if sample_btn:
                st.session_state["sample_cal_txt"] = (
                    "Kurukshetra University (CDOE) July 2026 Batch\n"
                    "Orientation & LMS Activation: 10th August 2026\n"
                    "Live Online PCP Sessions: 18th August 2026 to 20th November 2026\n"
                    "Continuous Internal Assessment (CIA) Submission: Before 25th November 2026\n"
                    "Term End Online Examination: 05th December 2026 to 22nd December 2026\n"
                    "Result Declaration: January 2027"
                )

            raw_cal_text = st.text_area(
                "Extracted / Pasted Calendar Text",
                value=st.session_state.get("sample_cal_txt", ""),
                height=130,
            )

            if st.button("Run Auto-Extraction Engine", type="primary", use_container_width=True):
                file_text = extract_text_from_uploaded_file(uploaded_cal_file)
                drive_fetched_text = ""
                if source_mode == "Google Drive Link" and gdrive_url.strip():
                    ok_drive, fetched_body = fetch_public_google_sheet_or_doc(gdrive_url)
                    if ok_drive:
                        drive_fetched_text = fetched_body
                        st.info("🔗 Live content fetched directly from Google Sheet / Google Doc link!")
                combined_text = "\n".join(
                    [t for t in [file_text, drive_fetched_text, raw_cal_text, gdrive_url] if t.strip()]
                )
                src_label = (
                    uploaded_cal_file.name
                    if uploaded_cal_file
                    else (gdrive_url if gdrive_url else "Manual Calendar Text")
                )
                target_u = "" if chosen_uni in ["-- Auto-Detect from Document / Link --", "+ Add New University..."] else chosen_uni
                meta_payload = {
                    "university": target_u,
                    "admissionBatch": ext_batch,
                    "academicSession": ext_session,
                    "program": ext_prog,
                    "specialization": ext_spec,
                    "semester": ext_sem,
                }
                st.session_state.extracted_preview = run_calendar_extraction(combined_text, meta_payload, src_label)
                st.session_state["last_extract_source"] = {
                    "fileName": uploaded_cal_file.name if uploaded_cal_file else f"GDrive_Import_{ext_batch.replace(' ', '_')}.pdf",
                    "sourceType": "Google Drive Sync" if source_mode == "Google Drive Link" else "File Upload",
                    "sourceUrl": gdrive_url if source_mode == "Google Drive Link" else f"local://{uploaded_cal_file.name if uploaded_cal_file else 'calendar.pdf'}",
                }
                st.success(f"Extracted {len(st.session_state.extracted_preview)} milestones! Review on the right.")

        with col_right:
            st.markdown("#### Extracted Milestones & Department Mapping Preview")
            preview_list = st.session_state.extracted_preview
            if not preview_list:
                st.info("Upload a calendar file or paste a Google Drive link on the left to preview extracted milestones.")
            else:
                for item in preview_list:
                    st.markdown(
                        f"**[{item['department']}]** {item['title']}  \n"
                        f"📅 `{item['displayDate']}` • 🏛️ {item['university']} • 🎓 {item['admissionBatch']} ({item['semester']})"
                    )
                    st.divider()

                def _execute_master_sync():
                        st.session_state.activities = preview_list + st.session_state.activities
                        src_meta = st.session_state.get("last_extract_source", {})
                        target_uni = preview_list[0]["university"]
                        st.session_state.depository.insert(
                            0,
                            {
                                "id": f"dep-{int(datetime.now().timestamp())}",
                                "university": target_uni,
                                "admissionBatch": preview_list[0]["admissionBatch"],
                                "academicSession": preview_list[0]["academicSession"],
                                "semester": preview_list[0]["semester"],
                                "fileName": src_meta.get("fileName", "Uploaded_Academic_Calendar.pdf"),
                                "sourceType": src_meta.get("sourceType", "File Upload"),
                                "sourceUrl": src_meta.get("sourceUrl", "local://calendar.pdf"),
                                "uploadedBy": f"{user['name']} ({user['roleLabel']})",
                                "uploadedAt": datetime.now().strftime("%Y-%m-%d %I:%M %p"),
                                "extractedCount": len(preview_list),
                                "status": "Verified & Archived",
                                "linkedReports": [
                                    {
                                        "reportName": f"{target_uni[:12].replace(' ', '_')}_{preview_list[0]['admissionBatch'].replace(' ', '')}_Initial_Plan.csv",
                                        "reportType": "CSV Schedule",
                                        "generatedAt": datetime.now().strftime("%Y-%m-%d %I:%M %p"),
                                        "generatedBy": user["name"],
                                        "departmentScope": "All Departments",
                                    }
                                ],
                            },
                        )
                        st.session_state.extracted_preview = []
                        st.success("Synced to schedule and archived in Central Depository!")
                        st.rerun()

                if st.button("Sync to Master Schedule & Archive in Central Depository", type="primary", use_container_width=True):
                    confirm_destructive_action(
                        "Sync to Master Schedule",
                        f"Add {len(preview_list)} extracted milestones for {preview_list[0]['university']} to the Master Schedule and Central Depository?",
                        _execute_master_sync
                    )


# ============================================================================
# TAB 2: MULTI-UNIVERSITY COMMAND & OVERLAP RADAR
# ============================================================================
with tab2:
    st.subheader("Step 2: Cross-University Schedule Overlap Radar & Portfolio Matrix")

    # Detect overlapping Exam / CIA / Live Session windows across universities
    overlap_candidates = [
        a
        for a in st.session_state.activities
        if a["category"] in ["Term-End Examinations", "Internal Marks / CIA / Assignments", "Live Online Sessions / PCP"]
    ]
    clashes = []
    seen_keys = set()
    for i in range(len(overlap_candidates)):
        for j in range(i + 1, len(overlap_candidates)):
            a, b = overlap_candidates[i], overlap_candidates[j]
            if a["university"] != b["university"] and a["category"] == b["category"]:
                if a["startDate"] <= b["endDate"] and b["startDate"] <= a["endDate"]:
                    key = "|".join(sorted([a["university"], b["university"], a["category"]]))
                    if key not in seen_keys:
                        seen_keys.add(key)
                        clashes.append((a, b))

    if clashes:
        st.warning(f"⚠️ **{len(clashes)} Cross-University Schedule Overlap(s) Detected** — Coordinate faculty & exam proctoring bandwidth:")
        for a, b in clashes:
            st.markdown(
                f"- **Overlap ({a['category']}):** *{a['university']}* (`{a['displayDate']}`) **vs.** *{b['university']}* (`{b['displayDate']}`)"
            )
    else:
        st.success("No overlapping Exam, CIA, or Live Session windows detected across universities.")

    st.divider()
    cols = st.columns(3)
    for idx, uni in enumerate(st.session_state.universities):
        uni_acts = [a for a in st.session_state.activities if a["university"] == uni["name"]]
        uni_vault = [d for d in st.session_state.depository if d["university"] == uni["name"]]
        with cols[idx % 3]:
            st.markdown(
                f"""
                <div class="card-box">
                    <strong>{uni['shortName']}</strong><br/>
                    <span style="font-size:0.95rem;font-weight:700;color:#0f172a;">{uni['name']}</span><br/>
                    <span style="font-size:0.75rem;color:#64748b;">{uni['location']} • {uni['accreditation']}</span><br/><br/>
                    <span style="font-size:0.8rem;">📌 Milestones: <strong>{len(uni_acts)}</strong> &nbsp;|&nbsp; 🗂️ Vault Docs: <strong>{len(uni_vault)}</strong></span>
                </div>
                """,
                unsafe_allow_html=True,
            )


# ============================================================================
# TAB 3: SCHEDULE & INTERMEDIATE BRIDGE ACTIVITIES (YTBP / NYP SUPPORT)
# ============================================================================
with tab3:
    st.subheader("Step 3: Master Academic Schedule & Intermediate Bridge Activities")
    st.caption(
        f"Logged in as **{user['roleLabel']}** • You can add or update milestones belonging to: "
        f"**{', '.join(perms['allowed_departments']) if perms['allowed_departments'] else 'Read-Only (No Edit Rights)'}**."
    )

    if user["role"] != "AUDITOR" and perms["allowed_departments"]:
        with st.expander("➕ Plan New University Milestone or Intermediate Bridge Activity"):
            with st.form("add_activity_form"):
                fa1, fa2, fa3 = st.columns(3)
                f_uni = fa1.selectbox("University", permitted_uni_names)
                f_batch = fa2.text_input("Admission Batch", value="July 2026")
                f_session = fa3.text_input("Academic Session", value="July 2026 – June 2027")

                fb1, fb2, fb3 = st.columns(3)
                f_prog = fb1.text_input("Program", value="MBA")
                f_spec = fb2.text_input("Specialization", value="General")
                f_sem = fb3.selectbox("Semester", ["Sem 1", "Sem 2", "Sem 3", "Sem 4", "Sem 5", "Sem 6"])

                fc1, fc2, fc3 = st.columns(3)
                f_dept = fc1.selectbox("Lead Department (Your Rights)", perms["allowed_departments"])
                f_cat = fc2.selectbox("Category", CATEGORIES, index=CATEGORIES.index("Bridge / Intermediate Activity"))
                f_status = fc3.selectbox("Status (incl. YTBP / NYP)", ALL_STATUS_OPTIONS, index=1)

                f_title = st.text_input("Activity / Bridge Title*", placeholder="e.g., Bridge Activity: Provisional LMS Orientation & Doubt Clearing")
                fd1, fd2 = st.columns(2)
                f_start = fd1.date_input("Start Date", value=date(2027, 2, 1))
                f_end = fd2.date_input("Target End Date", value=date(2027, 2, 15))
                f_notes = st.text_input("Operational Notes / Bridge Context")

                if st.form_submit_button("Save Activity to Schedule", type="primary"):
                    if f_title.strip():
                        st.session_state.activities.insert(
                            0,
                            {
                                "id": f"act-{int(datetime.now().timestamp())}",
                                "university": f_uni,
                                "admissionBatch": f_batch,
                                "academicSession": f_session,
                                "program": f_prog,
                                "specialization": f_spec,
                                "semester": f_sem,
                                "department": f_dept,
                                "category": f_cat,
                                "title": f_title.strip(),
                                "startDate": f_start.strftime("%Y-%m-%d"),
                                "endDate": f_end.strftime("%Y-%m-%d"),
                                "displayDate": f"{f_start.strftime('%d %b %Y')} – {f_end.strftime('%d %b %Y')}",
                                "status": f_status,
                                "owner": f"{f_dept} Manager",
                                "notes": f_notes,
                                "deptPlans": [],
                                "closureProof": None,
                            },
                        )
                        st.success("Added activity to schedule!")
                        st.rerun()

    if not filtered_activities:
        st.info("No matching activities found for the selected filters.")
    else:
        df_display = pd.DataFrame(
            [
                {
                    "ID": a["id"],
                    "University": a["university"],
                    "Batch": a["admissionBatch"],
                    "Session": a["academicSession"],
                    "Program / Sem": f"{a['program']} ({a['specialization']}) • {a['semester']}",
                    "Lead Dept": a["department"],
                    "Category": a["category"],
                    "Milestone": a["title"],
                    "Schedule Window": a["displayDate"],
                    "Status": a["status"],
                    "HOD Outcome": (
                        f"{a['closureProof']['timeliness']} ({a['closureProof']['actualCompletionDate']})"
                        if a.get("closureProof")
                        else "Pending"
                    ),
                }
                for a in filtered_activities
            ]
        )
        st.dataframe(df_display, use_container_width=True, hide_index=True)
        # Quick Inline Status Updater (filtered strictly to activities the user has rights to edit)
        editable_activities = [a for a in filtered_activities if can_user_edit_activity(a)]
        if editable_activities:
            st.markdown("#### Quick Status Update (Your Authorized Department Milestones)")
            u_col1, u_col2, u_col3 = st.columns([2.2, 1, 0.8])
            target_act_id = u_col1.selectbox(
                "Select Authorized Milestone",
                options=[a["id"] for a in editable_activities],
                format_func=lambda aid: next(
                    f"[{x['university'][:18]} • {x['semester']} • {x['department']}] {x['title']}"
                    for x in editable_activities
                    if x["id"] == aid
                ),
            )
            new_st = u_col2.selectbox("New Status", ALL_STATUS_OPTIONS, key="quick_status_sel")
            if u_col3.button("Update Status", use_container_width=True):
                for a in st.session_state.activities:
                    if a["id"] == target_act_id and can_user_edit_activity(a):
                        a["status"] = new_st
                st.success(f"Status updated to {new_st}")
                st.rerun()
        elif user["role"] != "AUDITOR":
            st.info("No milestones in the current filter belong to your assigned department rights for editing.")


# ============================================================================
# TAB 4: SEQUENTIAL DEPARTMENT WORKBOARDS (LMS -> LIVE SESSION -> EXAM)
# ============================================================================
with tab4:
    st.subheader("Step 4: Sequential Department Execution (Stage 1: LMS → Stage 2: Online Session → Stage 3: Exam)")
    stages = [
        ("LMS Operations", "Stage 1: LMS Setup & Content"),
        ("Online Session Dept", "Stage 2: Live Classes & PCP"),
        ("Exam Department", "Stage 3: CIA & Final Exams"),
    ]
    d_cols = st.columns(3)
    for idx, (dept_name, stage_label) in enumerate(stages):
        with d_cols[idx]:
            st.markdown(f"#### {stage_label}")
            st.caption(f"Department: **{dept_name}**")
            dept_items = [
                a
                for a in filtered_activities
                if a["department"] == dept_name or any(dp["dept"] == dept_name for dp in a.get("deptPlans", []))
            ]
            if not dept_items:
                st.info("No milestones under active filters.")
            for item in dept_items:
                with st.container(border=True):
                    st.markdown(f"**{item['title']}**")
                    st.caption(f"{item['university']} • {item['admissionBatch']} • {item['semester']}")
                    st.markdown(f"📅 `{item['displayDate']}` | Status: **{item['status']}**")
                    for dp in item.get("deptPlans", []):
                        st.markdown(f"- *[{dp['dept']}]* {dp['task']} (`{dp['status']}`)")


# ============================================================================
# TAB 5: HOD OUTCOME DATE EXTRACTION & SEMESTER SESSION CLOSURE
# ============================================================================
with tab5:
    st.subheader("Step 5: HOD Outcome Date Extraction & Session Closure")
    st.caption(
        "Enter an HOD outcome remark or upload a completion log (e.g. 'Result declared on 12/06/2027' or '10th May 2027'). The system extracts the date and classifies it as **In Advance**, **On Time**, or **Delayed**."
    )

    editable_for_closure = [a for a in filtered_activities if can_user_edit_activity(a)]
    if editable_for_closure:
        with st.form("hod_outcome_form"):
            sel_close_id = st.selectbox(
                "Select Your Authorized Activity to Record HOD Outcome & Close",
                options=[a["id"] for a in editable_for_closure],
                format_func=lambda aid: next(
                    f"[{x['university'][:20]} • {x['semester']} • {x['department']}] {x['title']} (Target: {x['endDate']})"
                    for x in editable_for_closure
                    if x["id"] == aid
                ),
            )
            target_obj = next(a for a in editable_for_closure if a["id"] == sel_close_id)
            hc1, hc2 = st.columns([1.4, 1])
            outcome_text = hc1.text_input(
                "HOD Outcome Statement / Actual Completion Date (Any Format)*",
                value=f"Result declared / Completed on {target_obj['endDate']}",
                help="Supports DD/MM/YYYY, 12th June 2027, YYYY-MM-DD, or Month YYYY",
            )
            proof_url = hc2.text_input(
                "Google Sheet / Drive Proof Link (Optional)",
                value=f"https://docs.google.com/spreadsheets/d/1{sel_close_id}_outcome_log/edit",
            )

            hm1, hm2, hm3 = st.columns(3)
            planned_cnt = hm1.text_input("Planned Count", value="16")
            conducted_cnt = hm2.text_input("Conducted Count", value="16")
            comp_pct = hm3.text_input("Attendance / Completion %", value="94%")

            if st.form_submit_button("Extract Outcome Date & Close Activity", type="primary"):
                live_sheet_text = ""
                if proof_url.strip():
                    ok_sheet, sheet_body = fetch_public_google_sheet_or_doc(proof_url)
                    if ok_sheet:
                        live_sheet_text = f"\n{sheet_body[:1500]}"
                parsed = parse_outcome_date_and_variance(f"{outcome_text}{live_sheet_text}", target_obj["endDate"])
                timeliness = parsed["timeliness"] if parsed else "On Time"
                actual_dt = parsed["formattedDate"] if parsed else date.today().strftime("%d %b %Y")
                var_label = parsed["varianceLabel"] if parsed else "Verified on target window"

                for a in st.session_state.activities:
                    if a["id"] == sel_close_id:
                        a["status"] = "Delayed" if timeliness == "Delayed" else "Closed / Verified"
                        a["closureProof"] = {
                            "actualCompletionDate": actual_dt,
                            "timeliness": timeliness,
                            "varianceLabel": var_label,
                            "plannedCount": planned_cnt,
                            "conductedCount": conducted_cnt,
                            "attendanceOrCompletionPct": comp_pct,
                            "sourceUrl": proof_url,
                            "verifiedBy": f"{user['name']} ({user['roleLabel']})",
                        }

                # Archive proof report in Central Depository
                for rec in st.session_state.depository:
                    if rec["university"] == target_obj["university"]:
                        rec["linkedReports"].insert(
                            0,
                            {
                                "reportName": f"HOD_Outcome_{timeliness.replace(' ', '')}_{target_obj['semester']}_{target_obj['department'].replace(' ', '')}.csv",
                                "reportType": f"HOD Outcome Proof ({timeliness})",
                                "generatedAt": datetime.now().strftime("%Y-%m-%d %I:%M %p"),
                                "generatedBy": f"{user['name']} ({user['roleLabel']})",
                                "departmentScope": f"{target_obj['department']} ({actual_dt} • {var_label})",
                            },
                        )
                st.success(f"Extracted Date: {actual_dt} → Classified as **{timeliness}** ({var_label}) & archived!")
                st.rerun()

    st.divider()
    st.markdown("#### Reconciled HOD Outcomes & Timeliness Log")
    closed_items = [a for a in filtered_activities if a.get("closureProof")]
    if not closed_items:
        st.info("No HOD outcome dates recorded yet under the active filter. Submit one above to classify SLA timeliness.")
    else:
        for item in closed_items:
            cp = item["closureProof"]
            badge_cls = (
                "badge-advance"
                if cp["timeliness"] == "In Advance"
                else ("badge-delayed" if cp["timeliness"] == "Delayed" else "badge-ontime")
            )
            st.markdown(
                f"""
                <div class="card-box">
                    <span class="{badge_cls}">{cp['timeliness']} • {cp['varianceLabel']}</span>
                    &nbsp; <strong>{item['title']}</strong><br/>
                    <span style="font-size:0.8rem;color:#475569;">
                        {item['university']} • {item['admissionBatch']} • {item['semester']} ({item['department']})<br/>
                        Target Deadline: <strong>{item['endDate']}</strong> | Extracted Actual Date: <strong>{cp['actualCompletionDate']}</strong> | Conduction: <strong>{cp['conductedCount']}/{cp['plannedCount']} ({cp['attendanceOrCompletionPct']})</strong>
                    </span>
                </div>
                """,
                unsafe_allow_html=True,
            )


# ============================================================================
# TAB 6: CENTRAL DEPOSITORY & LINKED ACTIVITY REPORTS VAULT
# ============================================================================
with tab6:
    st.subheader("Step 6: Central Calendar, HOD Proof & Activity Report Depository")

    # Export & Auto-Archive Master CSV Report
    export_df = pd.DataFrame(
        [
            {
                "University": a["university"],
                "Admission Batch": a["admissionBatch"],
                "Academic Session": a["academicSession"],
                "Program": a["program"],
                "Specialization": a["specialization"],
                "Semester": a["semester"],
                "Lead Department": a["department"],
                "Category": a["category"],
                "Planned Activity": a["title"],
                "Target Schedule": a["displayDate"],
                "Start Date": a["startDate"],
                "Target End Date": a["endDate"],
                "Status": a["status"],
                "HOD Extracted Outcome Date": a["closureProof"]["actualCompletionDate"] if a.get("closureProof") else "Pending",
                "SLA Timeliness": a["closureProof"]["timeliness"] if a.get("closureProof") else "Pending",
                "Variance": a["closureProof"]["varianceLabel"] if a.get("closureProof") else "-",
            }
            for a in filtered_activities
        ]
    )

    csv_bytes = export_df.to_csv(index=False).encode("utf-8")
    st.download_button(
        label="📥 Download Filtered Activity & HOD Outcome Report (.CSV)",
        data=csv_bytes,
        file_name=f"Academic_Activity_Report_{datetime.now().strftime('%Y%m%d')}.csv",
        mime="text/csv",
        type="primary",
    )

    st.divider()
    for rec in st.session_state.depository:
        if sel_uni != "All" and rec["university"] != sel_uni:
            continue
        with st.container(border=True):
            st.markdown(f"### 📁 {rec['fileName']}  `{rec['sourceType']}`")
            st.caption(
                f"🏛️ **{rec['university']}** | Batch: **{rec['admissionBatch']}** | Session: **{rec['academicSession']}** | Scope: {rec['semester']} | Uploaded {rec['uploadedAt']} by {rec['uploadedBy']}"
            )
            if rec.get("linkedReports"):
                st.markdown("**Linked Activity Reports & HOD Outcome Proofs:**")
                for rep in rec["linkedReports"]:
                    st.markdown(
                        f"- 📄 `{rep['reportName']}` — *{rep['reportType']}* ({rep['departmentScope']}) • {rep['generatedAt']}"
                    )
            else:
                st.caption("No linked reports archived against this calendar yet.")


# ============================================================================
# TAB 7: USER CREDENTIALS & ACCESS RIGHTS ADMINISTRATION
# ============================================================================
with tab7:
    st.subheader("Step 7: User Credentials & Portal Access Rights Management")
    st.caption(
        "Manage institutional users, OTP/SSO login eligibility, department permissions, and university-level access scopes."
    )

    users_df = pd.DataFrame(
        [
            {
                "Name": u["name"],
                "Email": u["email"],
                "Mobile": u["mobile"],
                "Assigned Role": ROLE_PERMISSIONS[u["role"]]["label"],
                "Department Rights": ", ".join(ROLE_PERMISSIONS[u["role"]]["allowed_departments"]) or "Read-Only Audit",
                "University Scope": "All Universities" if "ALL" in u.get("allowed_universities", ["ALL"]) else ", ".join(u["allowed_universities"]),
                "SSO Enabled": "Yes" if u.get("sso_enabled", True) else "No",
                "Account Status": "Active" if u.get("active", True) else "Suspended",
            }
            for u in st.session_state.authorized_users
        ]
    )
    st.dataframe(users_df, use_container_width=True, hide_index=True)

    if not perms.get("can_manage_users", False):
        st.info(
            f"🔒 Only **Admin Portal Managers** can provision new user credentials or modify role permissions. You are logged in as **{user['roleLabel']}**."
        )
    else:
        st.divider()
        col_add_u, col_mod_u = st.columns(2, gap="large")
        with col_add_u:
            st.markdown("#### ➕ Provision New Team Member Credentials")
            with st.form("provision_user_form"):
                nu_name = st.text_input("Full Name*", placeholder="e.g., Rajesh Verma")
                nu_email = st.text_input("Official Email ID*", placeholder="rajesh.verma@university-ops.edu.in")
                nu_mobile = st.text_input("Mobile Number (for OTP)", placeholder="+919820010099")
                nu_role = st.selectbox(
                    "Assign Role & Department Rights",
                    options=list(ROLE_PERMISSIONS.keys()),
                    format_func=lambda k: f"{ROLE_PERMISSIONS[k]['label']} ({', '.join(ROLE_PERMISSIONS[k]['allowed_departments']) or 'Audit Only'})",
                )
                nu_unis = st.multiselect(
                    "Authorized Universities (Leave empty for ALL universities)",
                    options=[u["name"] for u in st.session_state.universities],
                )
                nu_sso = st.checkbox("Allow Institutional SSO Login", value=True)

                if st.form_submit_button("Create Authorized User", type="primary"):
                    if nu_name.strip() and nu_email.strip():
                        if find_authorized_user(nu_email.strip()):
                            st.error("A user with this email already exists.")
                        else:
                            st.session_state.authorized_users.append(
                                {
                                    "id": f"usr-{int(datetime.now().timestamp())}",
                                    "name": nu_name.strip(),
                                    "email": nu_email.strip().lower(),
                                    "mobile": nu_mobile.strip(),
                                    "role": nu_role,
                                    "allowed_universities": nu_unis if nu_unis else ["ALL"],
                                    "sso_enabled": nu_sso,
                                    "active": True,
                                }
                            )
                            st.success(f"Provisioned access for {nu_name.strip()} ({ROLE_PERMISSIONS[nu_role]['label']})!")
                            st.rerun()
                    else:
                        st.error("Name and Official Email ID are required.")

        with col_mod_u:
            st.markdown("#### 🛠️ Modify Existing User Role / Status")
            with st.form("modify_user_form"):
                target_uid = st.selectbox(
                    "Select User Account",
                    options=[u["id"] for u in st.session_state.authorized_users],
                    format_func=lambda uid: next(
                        f"{x['name']} ({x['email']})" for x in st.session_state.authorized_users if x["id"] == uid
                    ),
                )
                target_u = next(u for u in st.session_state.authorized_users if u["id"] == target_uid)
                upd_role = st.selectbox(
                    "Update Role",
                    options=list(ROLE_PERMISSIONS.keys()),
                    index=list(ROLE_PERMISSIONS.keys()).index(target_u["role"]),
                    format_func=lambda k: ROLE_PERMISSIONS[k]["label"],
                )
                upd_active = st.checkbox("Account Active", value=target_u.get("active", True))
                upd_sso = st.checkbox("SSO Login Enabled", value=target_u.get("sso_enabled", True))

                if st.form_submit_button("Save Access Rights Changes"):
                    for u in st.session_state.authorized_users:
                        if u["id"] == target_uid:
                            u["role"] = upd_role
                            u["active"] = upd_active
                            u["sso_enabled"] = upd_sso
                    st.success(f"Updated access rights for {target_u['name']}.")
                    st.rerun()

        st.divider()
        st.markdown("#### 🔐 Streamlit Cloud `Secrets` Configuration (Google SSO + Drive/Sheets + Whitelisted Emails)")
        st.info(
            "Copy the generated **`secrets.toml`** snippet below into your Streamlit Cloud app (**Settings → Secrets**) so your team's email IDs, roles, and Google SSO (with Google Drive & Google Sheets read scopes) persist across every reboot."
        )

        # Build live secrets.toml snippet from current authorized users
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
