import io
import os
import re
import ssl
import json
import time
import random
import smtplib
import zipfile
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from datetime import datetime, date, timedelta

import pandas as pd
import requests
import streamlit as st

try:
    from pypdf import PdfReader
except Exception:
    PdfReader = None

try:
    import docx
except Exception:
    docx = None

try:
    from PIL import Image
    import pytesseract
except Exception:
    Image = None
    pytesseract = None


# ============================================================================
# PAGE CONFIG & EXECUTIVE OBSIDIAN + CRIMSON DESIGN SYSTEM (v4.0)
# ============================================================================
st.set_page_config(
    page_title="Multi-University Academic Operations & Depository",
    page_icon="🎓",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
    <style>
      .stApp { background-color: #F4F6F9; color: #111827; font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif; }
      section[data-testid="stSidebar"] { background-color: #111827 !important; border-right: 1px solid #1F2937; }
      section[data-testid="stSidebar"] p,
      section[data-testid="stSidebar"] span,
      section[data-testid="stSidebar"] label,
      section[data-testid="stSidebar"] h1,
      section[data-testid="stSidebar"] h2,
      section[data-testid="stSidebar"] h3,
      section[data-testid="stSidebar"] div[data-testid="stMarkdownContainer"] { color: #F9FAFB !important; }
      section[data-testid="stSidebar"] code {
        background-color: #1F2937 !important;
        color: #F9FAFB !important;
        border: 1px solid #374151 !important;
        padding: 3px 8px !important;
        border-radius: 6px !important;
      }
      section[data-testid="stSidebar"] div[data-testid="stAlert"] {
        background-color: rgba(229, 25, 55, 0.22) !important;
        border: 1px solid rgba(229, 25, 55, 0.65) !important;
      }
      section[data-testid="stSidebar"] div[data-testid="stAlert"] * { color: #FFFFFF !important; }
      .sidebar-profile-card {
        background: linear-gradient(145deg, #1F2937 0%, #111827 100%);
        border: 1px solid #374151;
        border-left: 4px solid #E51937;
        border-radius: 12px;
        padding: 14px;
        margin-bottom: 12px;
      }
      .sidebar-role-pill {
        display: inline-block;
        background: rgba(229, 25, 55, 0.25);
        border: 1px solid #E51937;
        color: #FFFFFF !important;
        font-weight: 700;
        font-size: 0.78rem;
        padding: 4px 10px;
        border-radius: 8px;
        margin-top: 6px;
      }
      .sidebar-email-pill {
        display: block;
        background: #0F172A;
        border: 1px solid #334155;
        color: #E2E8F0 !important;
        font-family: monospace;
        font-size: 0.74rem;
        padding: 5px 8px;
        border-radius: 6px;
        margin-top: 7px;
        word-break: break-all;
      }
      .hero-banner {
        background: linear-gradient(135deg, #111827 0%, #1E293B 65%, #111827 100%);
        padding: 20px 26px;
        border-radius: 16px;
        color: #FFFFFF;
        margin-bottom: 16px;
        border-bottom: 4px solid #E51937;
        box-shadow: 0 10px 25px -5px rgba(17, 24, 39, 0.2);
      }
      .hero-banner h2, .hero-banner p, .hero-banner span { color: #FFFFFF !important; }
      div[data-testid="stMetric"] {
        background-color: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-top: 3px solid #1E293B;
        border-radius: 14px;
        padding: 14px 16px;
        box-shadow: 0 2px 6px rgba(15, 23, 42, 0.04);
      }
      .stButton > button[kind="primary"] {
        background-color: #E51937 !important;
        border-color: #E51937 !important;
        color: #FFFFFF !important;
        font-weight: 700 !important;
        border-radius: 10px !important;
      }
      .stButton > button[kind="primary"]:hover {
        background-color: #C8102E !important;
        border-color: #C8102E !important;
      }
    </style>
    """,
    unsafe_allow_html=True,
)


# ============================================================================
# RBAC & DEFAULT CREDENTIALS (INCLUDING CONTENT CREATION DEPT)
# ============================================================================
ROLE_PERMISSIONS = {
    "ADMIN_PORTAL_MANAGER": {
        "label": "Associate Director / Admin Manager",
        "can_upload_calendar": True,
        "can_manage_users": True,
        "can_edit_all_depts": True,
        "allowed_departments": [
            "Content Creation Dept",
            "LMS Operations",
            "Online Session Dept",
            "Exam Department",
        ],
        "default_stage": 0,
    },
    "CONTENT_MANAGER": {
        "label": "Content Creation Manager",
        "can_upload_calendar": False,
        "can_manage_users": False,
        "can_edit_all_depts": False,
        "allowed_departments": ["Content Creation Dept"],
        "default_stage": 3,
    },
    "LMS_MANAGER": {
        "label": "LMS Operations Manager",
        "can_upload_calendar": False,
        "can_manage_users": False,
        "can_edit_all_depts": False,
        "allowed_departments": ["LMS Operations"],
        "default_stage": 3,
    },
    "SESSION_MANAGER": {
        "label": "Online Session Manager",
        "can_upload_calendar": False,
        "can_manage_users": False,
        "can_edit_all_depts": False,
        "allowed_departments": ["Online Session Dept"],
        "default_stage": 3,
    },
    "EXAM_MANAGER": {
        "label": "Exam Department Manager",
        "can_upload_calendar": False,
        "can_manage_users": False,
        "can_edit_all_depts": False,
        "allowed_departments": ["Exam Department"],
        "default_stage": 3,
    },
    "AUDITOR": {
        "label": "Academic Auditor",
        "can_upload_calendar": False,
        "can_manage_users": False,
        "can_edit_all_depts": False,
        "allowed_departments": [],
        "default_stage": 1,
    },
}

DEFAULT_USERS = [
    {
        "email": "sandeep.shrivastava@university-ops.edu.in",
        "mobile": "+919800000001",
        "name": "Dr. Sandeep Shrivastava",
        "role": "ADMIN_PORTAL_MANAGER",
        "universities": "All",
    },
    {
        "email": "content.manager@university-ops.edu.in",
        "mobile": "+919800000002",
        "name": "Kavita Joshi (Content Creation)",
        "role": "CONTENT_MANAGER",
        "universities": "All",
    },
    {
        "email": "lms.lead@university-ops.edu.in",
        "mobile": "+919800000003",
        "name": "Sneha Deshmukh (LMS)",
        "role": "LMS_MANAGER",
        "universities": "All",
    },
    {
        "email": "session.lead@university-ops.edu.in",
        "mobile": "+919800000004",
        "name": "Anand Kulkarni (Live Sessions)",
        "role": "SESSION_MANAGER",
        "universities": "All",
    },
    {
        "email": "exam.lead@university-ops.edu.in",
        "mobile": "+919800000005",
        "name": "Prof. Meera Nair (Exams)",
        "role": "EXAM_MANAGER",
        "universities": "All",
    },
    {
        "email": "auditor@university-ops.edu.in",
        "mobile": "+919800000006",
        "name": "Vikramjit Rao (Audit)",
        "role": "AUDITOR",
        "universities": "All",
    },
]

INITIAL_UNIVERSITIES = [
    {"id": "dypu", "name": "D.Y. Patil Deemed to be University, Navi Mumbai", "programs": ["MBA", "MCA", "BBA", "BCA"]},
    {"id": "svu", "name": "Sri Venkateswara University (CDOE), Tirupati", "programs": ["M.Com", "M.A. English", "MBA"]},
    {"id": "kuk", "name": "Kurukshetra University (CDOE)", "programs": ["MBA", "MCA", "M.Com", "BBA"]},
    {"id": "cutn", "name": "Central University of Tamil Nadu (CUTN)", "programs": ["MBA", "M.Com", "M.A. English"]},
    {"id": "vistas", "name": "VISTAS (Vels Institute of Science, Technology & Advanced Studies)", "programs": ["MBA", "MCA", "BBA", "BCA"]},
]

INITIAL_ACTIVITIES = [
    {
        "id": "dypu-cc-1",
        "university": "D.Y. Patil Deemed to be University, Navi Mumbai",
        "admissionBatch": "Jan 2027",
        "academicSession": "Jan 2027 – June 2027",
        "program": "MBA",
        "specialization": "General",
        "semester": "Sem 1",
        "department": "Content Creation Dept",
        "category": "SLM & Study Material Delivery",
        "title": "Deliver Sem 1 Verified SLM, E-Books & Study Guides to LMS Team",
        "startDate": "2026-12-20",
        "endDate": "2027-01-03",
        "displayDate": "Before 03 Jan 2027 (Ahead of LMS Go-Live)",
        "status": "In Progress",
        "managerDeadline": "2027-01-02",
        "owner": "Kavita Joshi (Content Creation)",
        "notes": "Hand over unit-wise PDFs & e-content packages to LMS Operations for learner upload.",
    },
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
        "title": "New LMS Access & SLM Upload (Within 48 Hrs of Verification)",
        "startDate": "2027-01-05",
        "endDate": "2027-01-31",
        "displayDate": "January 2027 (Within 48 Hours)",
        "status": "Completed",
        "managerDeadline": "2027-01-25",
        "owner": "Sneha Deshmukh (LMS)",
        "notes": "Upload SLM received from Content Creation Dept & activate student login.",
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
        "managerDeadline": "2027-05-05",
        "owner": "Anand Kulkarni (Live Sessions)",
        "notes": "Weekend live PCP lectures & moderated discussion forums.",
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
        "category": "Term-End Examinations",
        "title": "CIA Cutoff (14 May) & 1st Semester End Online Examinations",
        "startDate": "2027-05-14",
        "endDate": "2027-05-31",
        "displayDate": "CIA: 14 May | Exams: 15–31 May 2027",
        "status": "Action Required",
        "managerDeadline": "",
        "owner": "Prof. Meera Nair (Exams)",
        "notes": "Result Declaration: June 2027; 2nd Semester starts July 2027.",
    },
    {
        "id": "svu-s1-1",
        "university": "Sri Venkateswara University (CDOE), Tirupati",
        "admissionBatch": "July 2026",
        "academicSession": "July 2026 – June 2027",
        "program": "M.Com",
        "specialization": "General",
        "semester": "Sem 1",
        "department": "Online Session Dept",
        "category": "Live Online Sessions / PCP",
        "title": "Semester-I Commencement & PCP Live Academic Classes",
        "startDate": "2026-10-17",
        "endDate": "2027-01-31",
        "displayDate": "17 Oct 2026 – 31 Jan 2027",
        "status": "Completed",
        "managerDeadline": "2027-01-26",
        "owner": "Anand Kulkarni (Live Sessions)",
        "notes": "Orientation on 17 Oct 2026; PCP classes through 31 Jan 2027.",
    },
    {
        "id": "svu-s1-2",
        "university": "Sri Venkateswara University (CDOE), Tirupati",
        "admissionBatch": "July 2026",
        "academicSession": "July 2026 – June 2027",
        "program": "M.Com",
        "specialization": "General",
        "semester": "Sem 1",
        "department": "Exam Department",
        "category": "Term-End Examinations",
        "title": "Sem-I Term End Online Examination & Result Declaration",
        "startDate": "2027-03-03",
        "endDate": "2027-04-20",
        "displayDate": "Exams: 03 Mar 2027 | Results: 20 Apr 2027",
        "status": "Completed",
        "managerDeadline": "2027-04-15",
        "owner": "Prof. Meera Nair (Exams)",
        "notes": "Sem 2 commences 21 March 2027.",
    },
]

INITIAL_DEPOSITORY = [
    {
        "id": "dep-dypu-jan27",
        "university": "D.Y. Patil Deemed to be University, Navi Mumbai",
        "admissionBatch": "Jan 2027",
        "academicSession": "Jan 2027 – June 2027",
        "semester": "Sem 1",
        "fileName": "Academic Calendar (Jan 27).pdf",
        "sourceType": "PDF Upload",
        "uploadedBy": "Dr. Sandeep Shrivastava",
        "uploadedAt": "2026-12-08 10:15 AM",
        "extractedCount": 4,
        "status": "Verified & Archived",
    },
    {
        "id": "dep-svu-jul26",
        "university": "Sri Venkateswara University (CDOE), Tirupati",
        "admissionBatch": "July 2026",
        "academicSession": "July 2026 – June 2027",
        "semester": "Sem 1",
        "fileName": "SVU Academic Callender (1).pdf",
        "sourceType": "PDF Upload",
        "uploadedBy": "Dr. Sandeep Shrivastava",
        "uploadedAt": "2026-12-08 10:30 AM",
        "extractedCount": 2,
        "status": "Verified & Archived",
    },
]


# ============================================================================
# SESSION STATE INITIALIZATION
# ============================================================================
def load_authorized_users():
    users = [dict(u) for u in DEFAULT_USERS]
    try:
        if "authorized_users" in st.secrets:
            secret_users = [dict(u) for u in st.secrets["authorized_users"]]
            if secret_users:
                return secret_users
    except Exception:
        pass
    return users


def init_state():
    if "authorized_users" not in st.session_state:
        st.session_state.authorized_users = load_authorized_users()
    if "current_user" not in st.session_state:
        st.session_state.current_user = None
    if "pending_otp" not in st.session_state:
        st.session_state.pending_otp = None
    if "active_stage" not in st.session_state:
        st.session_state.active_stage = 0
    if "universities" not in st.session_state:
        st.session_state.universities = [dict(u) for u in INITIAL_UNIVERSITIES]
    if "activities" not in st.session_state:
        st.session_state.activities = [dict(a) for a in INITIAL_ACTIVITIES]
    if "depository" not in st.session_state:
        st.session_state.depository = [dict(d) for d in INITIAL_DEPOSITORY]
    if "extracted_preview" not in st.session_state:
        st.session_state.extracted_preview = []
    if "email_dispatch_logs" not in st.session_state:
        st.session_state.email_dispatch_logs = []
    if "notification_rules" not in st.session_state:
        st.session_state.notification_rules = {
            "Content Creation Dept": "content.manager@university-ops.edu.in",
            "LMS Operations": "lms.lead@university-ops.edu.in",
            "Online Session Dept": "session.lead@university-ops.edu.in",
            "Exam Department": "exam.lead@university-ops.edu.in",
            "Academic Audit": "auditor@university-ops.edu.in",
            "Alliance Partners": "alliance.coord@university-ops.edu.in",
        }
    if "notification_cc_rules" not in st.session_state:
        st.session_state.notification_cc_rules = {
            "Content Creation Dept": "sandeep.shrivastava@university-ops.edu.in",
            "LMS Operations": "sandeep.shrivastava@university-ops.edu.in",
            "Online Session Dept": "sandeep.shrivastava@university-ops.edu.in",
            "Exam Department": "sandeep.shrivastava@university-ops.edu.in",
            "Academic Audit": "sandeep.shrivastava@university-ops.edu.in",
            "Alliance Partners": "sandeep.shrivastava@university-ops.edu.in",
        }
    if "alliance_partner_map" not in st.session_state:
        st.session_state.alliance_partner_map = {
            u["name"]: "alliance.coord@university-ops.edu.in" for u in INITIAL_UNIVERSITIES
        }
    if "alliance_reminder_tracker" not in st.session_state:
        st.session_state.alliance_reminder_tracker = []


init_state()


# ============================================================================
# HELPER FUNCTIONS: WORKING DAYS, SMTP EMAIL, MULTI-FORMAT PARSER & OUTCOME SLA
# ============================================================================
def add_working_days(start_dt: date, working_days: int = 5) -> date:
    curr = start_dt
    added = 0
    while added < working_days:
        curr += timedelta(days=1)
        if curr.weekday() < 5:
            added += 1
    return curr


def _split_emails(raw_str: str) -> list:
    if not raw_str:
        return []
    seen = set()
    out = []
    for part in re.split(r"[,;\n]+", str(raw_str)):
        e = part.strip()
        if e and "@" in e and e.lower() not in seen:
            seen.add(e.lower())
            out.append(e)
    return out


def send_portal_email(to_emails: str, subject: str, headline: str, body_html: str, cc_emails: str = "", task_count: int = 0) -> tuple:
    clean_to = _split_emails(to_emails)
    clean_cc = _split_emails(cc_emails)
    all_recipients = clean_to + [c for c in clean_cc if c.lower() not in {t.lower() for t in clean_to}]

    status_msg = "Logged (Configure [smtp] in Streamlit Secrets for live SMTP delivery)"
    ok = True

    try:
        if "smtp" in st.secrets and all_recipients:
            cfg = st.secrets["smtp"]
            host = cfg.get("host", "smtp.gmail.com")
            port = int(cfg.get("port", 587))
            username = cfg.get("username", "")
            password = cfg.get("password", "")
            from_email = cfg.get("from_email", username)

            msg = MIMEMultipart("alternative")
            msg["Subject"] = subject
            msg["From"] = f"Academic Operations Portal <{from_email}>"
            msg["To"] = ", ".join(clean_to)
            if clean_cc:
                msg["Cc"] = ", ".join(clean_cc)

            full_html = f"""
            <div style="font-family:Arial,sans-serif;max-width:640px;margin:auto;border:1px solid #e2e8f0;border-radius:12px;overflow:hidden;">
              <div style="background:#111827;color:#ffffff;padding:18px 22px;border-bottom:4px solid #E51937;">
                <div style="font-size:11px;text-transform:uppercase;letter-spacing:1px;color:#FCA5A5;">Academic Operations Governance</div>
                <h2 style="margin:6px 0 0 0;font-size:18px;">{headline}</h2>
              </div>
              <div style="padding:20px 22px;color:#111827;font-size:14px;line-height:1.6;">
                {body_html}
              </div>
              <div style="background:#f8fafc;padding:12px 22px;font-size:11px;color:#64748b;border-top:1px solid #e2e8f0;">
                Multi-University Academic Operations &amp; Depository • Dr. Sandeep Shrivastava (Associate Director)
              </div>
            </div>
            """
            msg.attach(MIMEText(full_html, "html"))

            if port == 465:
                ctx = ssl.create_default_context()
                with smtplib.SMTP_SSL(host, port, context=ctx, timeout=12) as server:
                    server.login(username, password)
                    server.sendmail(from_email, all_recipients, msg.as_string())
            else:
                with smtplib.SMTP(host, port, timeout=12) as server:
                    server.starttls()
                    server.login(username, password)
                    server.sendmail(from_email, all_recipients, msg.as_string())
            status_msg = f"Sent via SMTP ({host})"
    except Exception as ex:
        ok = False
        status_msg = f"SMTP Error: {ex}"

    st.session_state.email_dispatch_logs.insert(
        0,
        {
            "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "to": ", ".join(clean_to) or "N/A",
            "cc": ", ".join(clean_cc) or "-",
            "subject": subject,
            "headline": headline,
            "tasks": task_count,
            "status": status_msg,
        },
    )
    return ok, status_msg


def send_sla_commitment_email_to_members(university: str, batch: str, dept: str, tasks: list) -> tuple:
    to_str = st.session_state.notification_rules.get(dept, "")
    cc_str = st.session_state.notification_cc_rules.get(dept, "")
    if not to_str:
        return False, f"No primary recipient configured for {dept}"

    rows_html = "".join(
        f"<tr><td style='padding:8px;border:1px solid #e2e8f0;'>{t['semester']}</td>"
        f"<td style='padding:8px;border:1px solid #e2e8f0;'><strong>{t['title']}</strong></td>"
        f"<td style='padding:8px;border:1px solid #e2e8f0;'>{t['displayDate']}</td>"
        f"<td style='padding:8px;border:1px solid #e2e8f0;color:#E51937;font-weight:bold;'>{t['endDate']}</td></tr>"
        for t in tasks
    )
    slm_note = (
        "<p style='background:#FFF1F2;border-left:4px solid #E51937;padding:10px;'>"
        "<strong>Content Creation &amp; SLM Action:</strong> Please review the academic calendar milestones below and ensure verified Self-Learning Material (SLM) and learner study packages are handed over to the <strong>LMS Operations</strong> team at least 5 days prior to student onboarding.</p>"
        if dept == "Content Creation Dept"
        else ""
    )
    body = f"""
    <p>Dear <strong>{dept}</strong> Team,</p>
    <p>New academic calendar milestones have been published for <strong>{university}</strong> (Intake Batch: <strong>{batch}</strong>).</p>
    {slm_note}
    <table style="width:100%;border-collapse:collapse;font-size:13px;margin:12px 0;">
      <thead><tr style="background:#f1f5f9;">
        <th style="padding:8px;border:1px solid #e2e8f0;text-align:left;">Sem</th>
        <th style="padding:8px;border:1px solid #e2e8f0;text-align:left;">Deliverable</th>
        <th style="padding:8px;border:1px solid #e2e8f0;text-align:left;">Calendar Window</th>
        <th style="padding:8px;border:1px solid #e2e8f0;text-align:left;">Target Deadline</th>
      </tr></thead>
      <tbody>{rows_html}</tbody>
    </table>
    <p><strong>Action Required (Within 24 Hours):</strong> Please log in to <strong>Step 4</strong> of the Academic Operations Portal and commit your target completion date.</p>
    """
    return send_portal_email(
        to_emails=to_str,
        cc_emails=cc_str,
        subject=f"[Academic Operations] Action Required: {dept} Deliverables — {university} ({batch})",
        headline=f"SLA Commitment Required: {dept}",
        body_html=body,
        task_count=len(tasks),
    )


def extract_text_from_uploaded_file(uploaded_file) -> str:
    name = uploaded_file.name.lower()
    raw_bytes = uploaded_file.getvalue()

    if name.endswith(".pdf") and PdfReader is not None:
        reader = PdfReader(io.BytesIO(raw_bytes))
        pages = []
        for idx, page in enumerate(reader.pages, start=1):
            pages.append(f"=== PAGE {idx} ===\n{page.extract_text() or ''}")
        return "\n".join(pages)

    if name.endswith(".docx") and docx is not None:
        document = docx.Document(io.BytesIO(raw_bytes))
        chunks = [p.text for p in document.paragraphs if p.text.strip()]
        for tbl in document.tables:
            for row in tbl.rows:
                chunks.append(" | ".join(c.text.strip() for c in row.cells if c.text.strip()))
        return "\n".join(chunks)

    if name.endswith((".xlsx", ".xls")):
        sheets = pd.read_excel(io.BytesIO(raw_bytes), sheet_name=None)
        chunks = []
        for sname, sdf in sheets.items():
            chunks.append(f"=== SHEET: {sname} ===")
            chunks.append(sdf.fillna("").astype(str).to_csv(index=False))
        return "\n".join(chunks)

    if name.endswith((".png", ".jpg", ".jpeg", ".tiff", ".bmp")) and Image is not None and pytesseract is not None:
        img = Image.open(io.BytesIO(raw_bytes))
        return pytesseract.image_to_string(img)

    if name.endswith(".zip"):
        chunks = []
        with zipfile.ZipFile(io.BytesIO(raw_bytes)) as zf:
            for zname in zf.namelist():
                if zname.lower().endswith((".txt", ".csv")):
                    chunks.append(zf.read(zname).decode("utf-8", errors="ignore"))
        return "\n".join(chunks)

    return raw_bytes.decode("utf-8", errors="ignore")


def resolve_fuzzy_circular_date(text_line: str, intake_year: int = 2026) -> str:
    months = {
        "jan": 1, "january": 1, "feb": 2, "february": 2, "mar": 3, "march": 3,
        "apr": 4, "april": 4, "may": 5, "jun": 6, "june": 6,
        "jul": 7, "july": 7, "aug": 8, "august": 8, "sep": 9, "sept": 9, "september": 9,
        "oct": 10, "october": 10, "nov": 11, "november": 11, "dec": 12, "december": 12,
    }
    m_full = re.search(
        r"(\d{1,2})(?:st|nd|rd|th)?\s+(Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|Jun(?:e)?|Jul(?:y)?|Aug(?:ust)?|Sep(?:t|tember)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)\s+(\d{4})",
        text_line,
        re.IGNORECASE,
    )
    if m_full:
        d = int(m_full.group(1))
        mo = months[m_full.group(2).lower()]
        yr = int(m_full.group(3))
        return f"{yr:04d}-{mo:02d}-{min(d, 28):02d}"

    m_range = re.search(
        r"(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s*(?:to|-|–)\s*(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*",
        text_line,
        re.IGNORECASE,
    )
    if m_range:
        mo = months[m_range.group(2).lower()[:3]]
        yr = intake_year if mo >= 7 else intake_year + 1
        return f"{yr:04d}-{mo:02d}-28"

    m_ord = re.search(
        r"(\d{1,2})(?:st|nd|rd|th)?\s+(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*",
        text_line,
        re.IGNORECASE,
    )
    if m_ord:
        d = int(m_ord.group(1))
        mo = months[m_ord.group(2).lower()[:3]]
        yr = intake_year if mo >= 7 else intake_year + 1
        return f"{yr:04d}-{mo:02d}-{min(d, 28):02d}"

    return f"{intake_year + 1:04d}-05-30"


def parse_calendar_milestones(raw_text: str, university: str, batch: str, session: str, program: str, spec: str, semester: str) -> list:
    detected_uni = university
    if not detected_uni:
        low = raw_text.lower()
        for u in st.session_state.universities:
            if u["id"] in low or u["name"].split()[0].lower() in low:
                detected_uni = u["name"]
                break
        if not detected_uni:
            detected_uni = st.session_state.universities[0]["name"]

    det_batch = "July 2026" if batch == "Auto-Detect from Calendar" else batch
    if batch == "Auto-Detect from Calendar":
        bm = re.search(r"(Jan(?:uary)?|Jul(?:y)?)\s*(202\d)", raw_text, re.IGNORECASE)
        if bm:
            det_batch = f"{'July' if bm.group(1).lower().startswith('jul') else 'Jan'} {bm.group(2)}"

    intake_yr_match = re.search(r"202\d", det_batch)
    intake_yr = int(intake_yr_match.group(0)) if intake_yr_match else 2026
    det_session = f"{det_batch} – June {intake_yr + 1}" if "Auto" in session else session
    det_prog = "MBA" if program == "Auto-Detect from Calendar" else program
    det_sem = "Sem 1" if semester == "Auto-Detect All Semesters" else semester

    rules = [
        (["slm", "study material", "e-book", "syllabus", "content"], "Content Creation Dept", "SLM & Study Material Delivery"),
        (["orientation", "induction", "lms", "commencement", "onboarding"], "LMS Operations", "Orientation & Onboarding"),
        (["live", "pcp", "session", "webinar", "discussion"], "Online Session Dept", "Live Online Sessions / PCP"),
        (["assignment", "cia", "internal", "exam", "mock", "result"], "Exam Department", "Term-End Examinations"),
    ]

    extracted = []
    for idx, line in enumerate(raw_text.splitlines()):
        clean = line.strip()
        if len(clean) < 5 or clean.startswith("==="):
            continue
        low = clean.lower()
        for kws, dept, cat in rules:
            if any(k in low for k in kws):
                iso_end = resolve_fuzzy_circular_date(clean, intake_yr)
                extracted.append(
                    {
                        "id": f"ext-{int(time.time())}-{idx}-{random.randint(10,99)}",
                        "university": detected_uni,
                        "admissionBatch": det_batch,
                        "academicSession": det_session,
                        "program": det_prog,
                        "specialization": spec or "General",
                        "semester": det_sem,
                        "department": dept,
                        "category": cat,
                        "title": clean[:110],
                        "startDate": iso_end,
                        "endDate": iso_end,
                        "displayDate": clean[:75],
                        "status": "Planned",
                        "managerDeadline": "",
                        "owner": f"{dept} Lead",
                        "notes": "Auto-extracted from academic calendar.",
                    }
                )
                break

    if not extracted:
        for idx, (dept, cat, title, d_str, iso) in enumerate(
            [
                ("Content Creation Dept", "SLM & Study Material Delivery", "Deliver Verified SLM & Learner Study Material to LMS Team", "Before LMS Onboarding", f"{intake_yr}-07-25"),
                ("LMS Operations", "Orientation & Onboarding", "LMS Portal Activation & SLM Upload (Within 48 Hrs)", "Intake Commencement", f"{intake_yr}-08-01"),
                ("Online Session Dept", "Live Online Sessions / PCP", "Live Online PCP Classes & Orientation Webinar", "Semester Teaching Window", f"{intake_yr}-11-15"),
                ("Exam Department", "Term-End Examinations", "CIA Internal Marks Cutoff & Term-End Examinations", "Semester End Window", f"{intake_yr}-12-20"),
            ]
        ):
            extracted.append(
                {
                    "id": f"ext-{int(time.time())}-def-{idx}",
                    "university": detected_uni,
                    "admissionBatch": det_batch,
                    "academicSession": det_session,
                    "program": det_prog,
                    "specialization": spec or "General",
                    "semester": det_sem,
                    "department": dept,
                    "category": cat,
                    "title": title,
                    "startDate": iso,
                    "endDate": iso,
                    "displayDate": d_str,
                    "status": "Planned",
                    "managerDeadline": "",
                    "owner": f"{dept} Lead",
                    "notes": "Baseline milestone generated from uploaded calendar.",
                }
            )
    return extracted


def parse_outcome_date_and_variance(raw_text: str, planned_end_iso: str) -> dict:
    m = re.search(r"(\d{4})-(\d{2})-(\d{2})", raw_text)
    actual_dt = None
    if m:
        actual_dt = date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    else:
        m2 = re.search(r"(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})", raw_text)
        if m2:
            actual_dt = date(int(m2.group(3)), int(m2.group(2)), int(m2.group(1)))
    if not actual_dt:
        actual_dt = date.today()

    try:
        py, pm, pd_day = [int(x) for x in planned_end_iso.split("-")]
        target_dt = date(py, pm, pd_day)
    except Exception:
        target_dt = actual_dt

    diff = (actual_dt - target_dt).days
    if diff < 0:
        timeliness = "In Advance"
        var_lbl = f"{abs(diff)} day(s) early"
    elif diff == 0:
        timeliness = "On Time"
        var_lbl = "Exact target date (0d variance)"
    else:
        timeliness = "Delayed"
        var_lbl = f"+{diff} day(s) late"

    return {
        "actual_date": actual_dt.isoformat(),
        "timeliness": timeliness,
        "variance": var_lbl,
    }


# ============================================================================
# STAGE 0: CREDENTIAL-VERIFIED 6-DIGIT OTP LOGIN GATEWAY
# ============================================================================
if st.session_state.current_user is None:
    st.markdown(
        """
        <div class="hero-banner">
          <span style="font-size:11px;font-weight:800;letter-spacing:0.08em;text-transform:uppercase;color:#FCA5A5 !important;">
            Institutional Governance &amp; SLA Delivery Suite
          </span>
          <h2 style="margin:4px 0 0 0;font-size:26px;font-weight:800;">🎓 Multi-University Academic Operations &amp; Depository</h2>
          <p style="margin:6px 0 0 0;font-size:13px;">Secure 6-Digit SMTP OTP Authentication • Content Creation → LMS → Online Session → Exam</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    col_info, col_login = st.columns([1.15, 1])
    with col_info:
        with st.container(border=True):
            st.subheader("🛡️ Login & Access Guidelines")
            st.markdown(
                """
                - **Authorized Institutional Access Only:** Sign in using your pre-registered institutional email ID or mobile number.
                - **6-Digit One-Time Password (OTP):** Every login dispatches a time-bound 6-digit verification code (valid for **5 minutes**) to your registered email inbox.
                - **Role-Based Operational Routing:**
                  - **Associate Director / Admin:** Full ingestion, university management, selective notifications & depository governance.
                  - **Content Creation Dept:** SLM & study material delivery milestones to LMS Operations.
                  - **LMS / Online Session / Exam Leads:** Role-locked execution & 24-hour SLA deadline commitment.
                """
            )

    with col_login:
        with st.container(border=True):
            st.subheader("🔐 Verify Credentials")
            login_id = st.text_input(
                "Registered Institutional Email ID or Mobile Number",
                placeholder="e.g., sandeep.shrivastava@university-ops.edu.in",
            )

            if st.button("📨 Send 6-Digit Verification OTP", type="primary", use_container_width=True):
                q = login_id.strip().lower()
                matched = next(
                    (
                        u
                        for u in st.session_state.authorized_users
                        if u["email"].lower() == q or u.get("mobile", "").lower() == q
                    ),
                    None,
                )
                if not matched:
                    st.error("Access Denied: Email ID or mobile number is not registered in the authorized directory.")
                else:
                    otp_val = f"{random.randint(100000, 999999)}"
                    st.session_state.pending_otp = {
                        "user": matched,
                        "otp": otp_val,
                        "expires": time.time() + 300,
                    }
                    ok, smtp_msg = send_portal_email(
                        to_emails=matched["email"],
                        subject=f"[Academic Operations] Your 6-Digit Login OTP: {otp_val}",
                        headline="One-Time Login Verification Code",
                        body_html=f"<p>Hello <strong>{matched['name']}</strong>,</p><p>Your 6-digit verification code is:</p><div style='font-size:28px;font-weight:800;letter-spacing:6px;color:#E51937;padding:12px 0;'>{otp_val}</div><p>This code expires in 5 minutes.</p>",
                    )
                    st.success(f"6-Digit OTP dispatched to {matched['email']} ({smtp_msg}).")
                    if "Logged" in smtp_msg:
                        st.info(f"Demo / Offline SMTP Preview OTP: **{otp_val}**")

            if st.session_state.pending_otp:
                entered_otp = st.text_input("Enter 6-Digit OTP", max_chars=6)
                if st.button("✅ Verify OTP & Enter Portal", type="primary", use_container_width=True):
                    pend = st.session_state.pending_otp
                    if time.time() > pend["expires"]:
                        st.error("OTP expired. Please request a new 6-digit code.")
                    elif entered_otp.strip() == pend["otp"]:
                        u = pend["user"]
                        st.session_state.current_user = u
                        st.session_state.pending_otp = None
                        st.session_state.active_stage = ROLE_PERMISSIONS[u["role"]]["default_stage"]
                        st.rerun()
                    else:
                        st.error("Invalid 6-digit OTP. Please try again.")
    st.stop()


# ============================================================================
# AUTHENTICATED WORKSPACE
# ============================================================================
user = st.session_state.current_user
perms = ROLE_PERMISSIONS[user["role"]]

display_user_name = user["name"]
if "sandeep" in display_user_name.lower() and not display_user_name.lower().startswith("dr."):
    display_user_name = f"Dr. {display_user_name}"

NAV_ITEMS = [
    "1️⃣ Upload & Extract",
    "2️⃣ Calendar Index",
    "3️⃣ Schedule & Bridge",
    "4️⃣ Content → LMS → Session → Exam",
    "5️⃣ HOD Closure & SLA",
    "6️⃣ Central Depository",
    "🔐 Users & SSO Rights",
]

with st.sidebar:
    st.markdown(
        f"""
        <div class="sidebar-profile-card">
          <div style="font-size:15px;font-weight:800;color:#FFFFFF;">👤 {display_user_name}</div>
          <div class="sidebar-role-pill">🛡️ {perms['label']}</div>
          <div class="sidebar-email-pill">{user['email']}</div>
          <div style="font-size:11px;color:#9CA3AF;margin-top:8px;line-height:1.4;">
            <strong>Scope:</strong> {', '.join(perms['allowed_departments']) or 'Read-Only Governance'}
          </div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.divider()
    st.markdown("### 🧭 Workspace Navigation")
    selected_nav = st.radio(
        "Navigate Modules",
        NAV_ITEMS,
        index=st.session_state.active_stage,
        label_visibility="collapsed",
    )
    st.session_state.active_stage = NAV_ITEMS.index(selected_nav)

    st.divider()
    if st.button("🚪 Sign Out", use_container_width=True):
        st.session_state.current_user = None
        st.session_state.pending_otp = None
        st.rerun()

# Top Executive Banner
st.markdown(
    f"""
    <div class="hero-banner">
      <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:8px;">
        <div>
          <span style="font-size:11px;font-weight:800;letter-spacing:0.08em;text-transform:uppercase;color:#FCA5A5 !important;">
            Executive Governance &amp; SLA Delivery Suite
          </span>
          <h2 style="margin:4px 0 0 0;font-size:22px;font-weight:800;">🎓 Multi-University Academic Operations &amp; Depository ({len(st.session_state.universities)} Universities Active)</h2>
        </div>
        <span style="background:rgba(229,25,55,0.25);border:1px solid #E51937;padding:5px 12px;border-radius:999px;font-size:12px;font-weight:700;">
          {perms['label']}
        </span>
      </div>
      <p style="margin:6px 0 0 0;font-size:13px;opacity:0.92;">
        Pipeline: <strong>1. Upload</strong> → <strong>2. Index</strong> → <strong>3. Schedule</strong> → <strong>4. Content Creation → LMS → Session → Exam</strong> → <strong>5. HOD Closure</strong> → <strong>6. Depository</strong>
      </p>
    </div>
    """,
    unsafe_allow_html=True,
)

# Global Top Filter Bar
df_all = pd.DataFrame(st.session_state.activities)
with st.container(border=True):
    f1, f2, f3, f4, f5, f6 = st.columns([1.4, 1, 0.9, 1.1, 0.9, 1.1])
    uni_opts = ["All"] + [u["name"] for u in st.session_state.universities]
    sel_uni = f1.selectbox("🏛️ University", uni_opts)
    batch_opts = ["All"] + (sorted(df_all["admissionBatch"].unique().tolist()) if not df_all.empty else [])
    sel_batch = f2.selectbox("📅 Batch", batch_opts)
    prog_opts = ["All"] + (sorted(df_all["program"].unique().tolist()) if not df_all.empty else [])
    sel_prog = f3.selectbox("🎓 Program", prog_opts)
    dept_opts = ["All", "Content Creation Dept", "LMS Operations", "Online Session Dept", "Exam Department"]
    sel_dept = f4.selectbox("🏢 Department", dept_opts)
    stat_opts = ["All", "YTBP", "Planned", "In Progress", "Action Required", "Completed", "Closed / Verified", "Delayed"]
    sel_stat = f5.selectbox("📌 Status", stat_opts)
    sel_search = f6.text_input("🔍 Search", placeholder="SLM, CIA, PCP...")

filtered_df = df_all.copy()
if not filtered_df.empty:
    if sel_uni != "All":
        filtered_df = filtered_df[filtered_df["university"] == sel_uni]
    if sel_batch != "All":
        filtered_df = filtered_df[filtered_df["admissionBatch"] == sel_batch]
    if sel_prog != "All":
        filtered_df = filtered_df[filtered_df["program"] == sel_prog]
    if sel_dept != "All":
        filtered_df = filtered_df[filtered_df["department"] == sel_dept]
    if sel_stat != "All":
        filtered_df = filtered_df[filtered_df["status"] == sel_stat]
    if sel_search.strip():
        q = sel_search.strip().lower()
        filtered_df = filtered_df[
            filtered_df["title"].str.lower().str.contains(q, na=False)
            | filtered_df["university"].str.lower().str.contains(q, na=False)
            | filtered_df["notes"].str.lower().str.contains(q, na=False)
        ]

# KPI Row
k1, k2, k3, k4, k5 = st.columns(5)
k1.metric("Planned Milestones", len(filtered_df))
k2.metric("SLM / Content Tasks", int((filtered_df["department"] == "Content Creation Dept").sum()) if not filtered_df.empty else 0)
k3.metric("Live / PCP Blocks", int((filtered_df["department"] == "Online Session Dept").sum()) if not filtered_df.empty else 0)
closed_cnt = int(filtered_df["status"].isin(["Completed", "Closed / Verified"]).sum()) if not filtered_df.empty else 0
k4.metric("Closed / Verified", f"{closed_cnt}/{len(filtered_df)}")
k5.metric("Depository Vault Docs", len(st.session_state.depository))

current_stage_idx = st.session_state.active_stage


# ============================================================================
# STAGE 1: ACADEMIC CALENDAR UPLOAD & AUTO-EXTRACTION
# ============================================================================
if current_stage_idx == 0:
    st.subheader("Step 1 of 6: Academic Calendar Upload & Auto-Extraction")
    st.caption("Upload university calendars (PDF, Word, Excel, CSV, OCR, ZIP) or Google Drive links and notify Content Creation, LMS, Session & Exam teams.")

    if not perms["can_upload_calendar"]:
        st.warning("Read-Only View: Only Associate Director / Admin Portal Manager can upload or sync new university calendars.")
    else:
        left_col, right_col = st.columns([1.15, 1])
        with left_col:
            uni_choices = [
                "-- Auto-Detect from Document / Link --",
                "+ Add New University...",
                "- Remove a University...",
            ] + [u["name"] for u in st.session_state.universities]
            chosen_uni_opt = st.selectbox("1️⃣ Select University (Add / Remove University)", uni_choices)

            if chosen_uni_opt == "+ Add New University...":
                with st.form("add_uni_form"):
                    new_u_name = st.text_input("New University Full Name")
                    new_u_progs = st.text_input("Programs (comma-separated)", value="MBA, MCA, BBA, BCA")
                    if st.form_submit_button("✅ Register University", type="primary"):
                        if new_u_name.strip():
                            st.session_state.universities.append(
                                {
                                    "id": f"uni-{int(time.time())}",
                                    "name": new_u_name.strip(),
                                    "programs": [p.strip() for p in new_u_progs.split(",") if p.strip()],
                                }
                            )
                            st.session_state.alliance_partner_map[new_u_name.strip()] = st.session_state.notification_rules.get("Alliance Partners", "")
                            st.success(f"Registered '{new_u_name.strip()}'!")
                            st.rerun()

            elif chosen_uni_opt == "- Remove a University...":
                rem_u = st.selectbox("Select University to Remove", [u["name"] for u in st.session_state.universities])
                if st.button("🗑️ Confirm Remove University", type="primary"):
                    st.session_state.universities = [u for u in st.session_state.universities if u["name"] != rem_u]
                    st.success(f"Removed '{rem_u}'.")
                    st.rerun()

            target_uni_clean = "" if chosen_uni_opt.startswith(("--", "+", "-")) else chosen_uni_opt

            b_col1, b_col2 = st.columns(2)
            in_batch = b_col1.selectbox("2️⃣ Admission Batch", ["Auto-Detect from Calendar", "July 2026", "Jan 2027", "July 2027"])
            in_session = b_col2.text_input("3️⃣ Academic Session", value="Auto-Detect per Semester (2026–2028)")

            p_col1, p_col2, p_col3 = st.columns(3)
            in_prog = p_col1.selectbox("4️⃣ Program", ["Auto-Detect from Calendar", "MBA", "MCA", "M.Com", "BBA", "BCA"])
            in_spec = p_col2.text_input("5️⃣ Specialization", value="General")
            in_sem = p_col3.selectbox("6️⃣ Semester", ["Auto-Detect All Semesters", "Sem 1", "Sem 2", "Sem 3", "Sem 4", "Sem 5", "Sem 6"])

            src_mode = st.radio("7️⃣ Calendar Source", ["Upload Calendar File", "Google Drive Link"], horizontal=True)
            uploaded_cal = None
            gdrive_url = ""
            if src_mode == "Upload Calendar File":
                uploaded_cal = st.file_uploader(
                    "Upload University Calendar (PDF, Word, Excel, CSV, TXT, Image OCR, ZIP)",
                    type=["pdf", "doc", "docx", "xlsx", "xls", "csv", "txt", "png", "jpg", "jpeg", "zip"],
                )
            else:
                gdrive_url = st.text_input("Paste Public Google Drive / Sheets Link")

            raw_cal_text = st.text_area("Extracted / Pasted Calendar Text", height=120)
            if st.button("⚡ Run Auto-Extraction Engine", type="primary", use_container_width=True):
                combined_txt = raw_cal_text
                if uploaded_cal is not None:
                    combined_txt = extract_text_from_uploaded_file(uploaded_cal) + "\n" + raw_cal_text
                elif gdrive_url.strip():
                    combined_txt = f"Google Drive Calendar ({gdrive_url})\n" + raw_cal_text

                st.session_state.extracted_preview = parse_calendar_milestones(
                    combined_txt, target_uni_clean, in_batch, in_session, in_prog, in_spec, in_sem
                )
                st.success(f"Extracted {len(st.session_state.extracted_preview)} milestone(s) ready for review.")

        with right_col:
            st.markdown("#### Extracted Milestones & Selective Notification Dispatch")
            if not st.session_state.extracted_preview:
                st.info("Upload a university calendar or paste a Google Drive link on the left to preview extracted milestones.")
            else:
                prev_df = pd.DataFrame(st.session_state.extracted_preview)
                st.dataframe(prev_df[["department", "semester", "title", "displayDate", "endDate"]], use_container_width=True)

                sync_mode = st.radio(
                    "Sync Mode",
                    [
                        "➕ Append / Add New Milestones (Keep Existing)",
                        "🔄 Replace Existing Milestones for Matching University / Batch / Semester",
                    ],
                )
                notify_depts = st.multiselect(
                    "Selectively Notify Department Leads (with Reporting Manager CC)",
                    ["Content Creation Dept", "LMS Operations", "Online Session Dept", "Exam Department"],
                    default=["Content Creation Dept", "LMS Operations", "Online Session Dept", "Exam Department"],
                )
                notify_alliance = st.checkbox("Also send schedule confirmation to University Alliance Partner", value=False)

                if st.button("✅ Sync to Master Schedule & Notify Selected", type="primary", use_container_width=True):
                    items = st.session_state.extracted_preview
                    u_name = items[0]["university"]
                    u_batch = items[0]["admissionBatch"]
                    u_sem = items[0]["semester"]

                    if sync_mode.startswith("🔄"):
                        st.session_state.activities = [
                            a for a in st.session_state.activities
                            if not (a["university"] == u_name and a["admissionBatch"] == u_batch and a["semester"] == u_sem)
                        ]

                    st.session_state.activities = items + st.session_state.activities
                    st.session_state.depository.insert(
                        0,
                        {
                            "id": f"dep-{int(time.time())}",
                            "university": u_name,
                            "admissionBatch": u_batch,
                            "academicSession": items[0]["academicSession"],
                            "semester": u_sem,
                            "fileName": uploaded_cal.name if uploaded_cal else "Calendar_Import.pdf",
                            "sourceType": "File Upload" if uploaded_cal else "Google Drive / Text",
                            "uploadedBy": display_user_name,
                            "uploadedAt": datetime.now().strftime("%Y-%m-%d %H:%M"),
                            "extractedCount": len(items),
                            "status": "Verified & Archived",
                        },
                    )

                    for d_name in notify_depts:
                        d_tasks = [t for t in items if t["department"] == d_name]
                        if d_tasks:
                            send_sla_commitment_email_to_members(u_name, u_batch, d_name, d_tasks)

                    if notify_alliance:
                        ap_email = st.session_state.alliance_partner_map.get(u_name, st.session_state.notification_rules.get("Alliance Partners", ""))
                        if ap_email:
                            send_portal_email(
                                to_emails=ap_email,
                                cc_emails=st.session_state.notification_cc_rules.get("Alliance Partners", ""),
                                subject=f"[Academic Operations] Official Calendar Synced — {u_name} ({u_batch})",
                                headline="Official Academic Calendar Synchronized",
                                body_html=f"<p>The official academic calendar for <strong>{u_name}</strong> ({u_batch}) has been synchronized across Content Creation, LMS, Live Session, and Exam teams.</p>",
                                task_count=len(items),
                            )

                    st.session_state.extracted_preview = []
                    st.success(f"Synced {len(items)} milestones for {u_name} and notified selected teams!")
                    st.rerun()

            with st.expander("⏳ University Calendar Not Received Yet? Generate Provisional (YTBP) & Trigger Alliance Partner"):
                ytbp_uni = st.selectbox("University Pending Calendar", [u["name"] for u in st.session_state.universities], key="ytbp_u")
                ytbp_batch = st.selectbox("Intake Batch", ["July 2026", "Jan 2027", "July 2027"], key="ytbp_b")
                if st.button("🚀 Generate Provisional YTBP & Email Alliance Partner", use_container_width=True):
                    base_dt = date.today() + timedelta(days=15)
                    provisional = [
                        {
                            "id": f"ytbp-{int(time.time())}-1",
                            "university": ytbp_uni,
                            "admissionBatch": ytbp_batch,
                            "academicSession": f"{ytbp_batch} Provisional",
                            "program": "MBA",
                            "specialization": "General",
                            "semester": "Sem 1",
                            "department": "Content Creation Dept",
                            "category": "SLM & Study Material Delivery",
                            "title": "[YTBP] Prepare & Hand Over Provisional Sem 1 SLM Package to LMS",
                            "startDate": base_dt.isoformat(),
                            "endDate": base_dt.isoformat(),
                            "displayDate": "YTBP (Awaiting University Circular)",
                            "status": "YTBP",
                            "managerDeadline": "",
                            "owner": "Content Creation Dept Lead",
                            "notes": "Provisional baseline until official calendar arrives.",
                        },
                        {
                            "id": f"ytbp-{int(time.time())}-2",
                            "university": ytbp_uni,
                            "admissionBatch": ytbp_batch,
                            "academicSession": f"{ytbp_batch} Provisional",
                            "program": "MBA",
                            "specialization": "General",
                            "semester": "Sem 1",
                            "department": "LMS Operations",
                            "category": "Orientation & Onboarding",
                            "title": "[YTBP] Stage Provisional LMS Shell & Student Onboarding Checklist",
                            "startDate": (base_dt + timedelta(days=5)).isoformat(),
                            "endDate": (base_dt + timedelta(days=5)).isoformat(),
                            "displayDate": "YTBP (Awaiting University Circular)",
                            "status": "YTBP",
                            "managerDeadline": "",
                            "owner": "LMS Operations Lead",
                            "notes": "Provisional baseline until official calendar arrives.",
                        },
                    ]
                    st.session_state.activities = provisional + st.session_state.activities
                    next_rem = add_working_days(date.today(), 5)
                    ap_to = st.session_state.alliance_partner_map.get(ytbp_uni, st.session_state.notification_rules.get("Alliance Partners", ""))
                    st.session_state.alliance_reminder_tracker.insert(
                        0,
                        {
                            "university": ytbp_uni,
                            "batch": ytbp_batch,
                            "allianceEmail": ap_to,
                            "lastSent": date.today().isoformat(),
                            "nextReminder": next_rem.isoformat(),
                            "count": 1,
                            "status": "Active (5-Working-Day Cycle)",
                        },
                    )
                    send_portal_email(
                        to_emails=ap_to,
                        cc_emails=st.session_state.notification_cc_rules.get("Alliance Partners", ""),
                        subject=f"[Academic Operations] Request for Official Academic Calendar — {ytbp_uni} ({ytbp_batch})",
                        headline="Official Academic Calendar Awaited (5-Working-Day TAT)",
                        body_html=f"<p>Dear Alliance Partner,</p><p>We have initiated provisional readiness for <strong>{ytbp_uni} ({ytbp_batch})</strong>. Kindly share the official academic calendar at your earliest convenience. Next automated follow-up is scheduled for <strong>{next_rem.isoformat()}</strong> (5 working days).</p>",
                    )
                    st.success(f"Generated YTBP baseline and initiated 5-working-day Alliance reminder (Next: {next_rem.isoformat()}).")
                    st.rerun()


# ============================================================================
# STAGE 2: CALENDAR INDEX & UNIVERSITY-WISE SELECTIVE REMINDER DISPATCH
# ============================================================================
elif current_stage_idx == 1:
    st.subheader("Step 2 of 6: Academic Calendar Compliance Index & Selective University Reminders")
    st.caption("Monitor uploaded vs. pending university calendars and dispatch selective university-wise reminders to Alliance Partners or Department Leads.")

    uploaded_unis = {d["university"] for d in st.session_state.depository}
    idx_rows = []
    for u in st.session_state.universities:
        u_acts = [a for a in st.session_state.activities if a["university"] == u["name"]]
        idx_rows.append(
            {
                "University": u["name"],
                "Calendar Status": "✅ Uploaded" if u["name"] in uploaded_unis else "⏳ Pending / YTBP",
                "Active Milestones": len(u_acts),
                "Alliance Partner": st.session_state.alliance_partner_map.get(u["name"], "Not Assigned"),
            }
        )
    st.dataframe(pd.DataFrame(idx_rows), use_container_width=True)

    st.markdown("#### 📨 University-Wise Selective Email & 5-Working-Day Reminder Dispatch")
    with st.container(border=True):
        sel_col1, sel_col2 = st.columns([1.2, 1])
        target_unis_sel = sel_col1.multiselect(
            "Select Specific University(ies) to Notify",
            [u["name"] for u in st.session_state.universities],
            default=[u["name"] for u in st.session_state.universities if u["name"] not in uploaded_unis][:1],
        )
        target_depts_sel = sel_col2.multiselect(
            "Select Department(s) for SLA Reminder (Optional)",
            ["Content Creation Dept", "LMS Operations", "Online Session Dept", "Exam Department"],
            default=["Content Creation Dept", "LMS Operations"],
        )

        btn_c1, btn_c2 = st.columns(2)
        if btn_c1.button("🔔 Send Selective Alliance Partner Reminder (5-Working-Day Clock)", type="primary", use_container_width=True):
            if not target_unis_sel:
                st.warning("Select at least one university above.")
            else:
                next_rem = add_working_days(date.today(), 5)
                for u_item in target_unis_sel:
                    ap_email = st.session_state.alliance_partner_map.get(u_item, st.session_state.notification_rules.get("Alliance Partners", ""))
                    send_portal_email(
                        to_emails=ap_email,
                        cc_emails=st.session_state.notification_cc_rules.get("Alliance Partners", ""),
                        subject=f"[Reminder] Official Academic Calendar Awaited — {u_item}",
                        headline=f"5-Working-Day Calendar Follow-Up: {u_item}",
                        body_html=f"<p>Dear Alliance Partner,</p><p>This is a targeted follow-up requesting the official academic calendar for <strong>{u_item}</strong> so Content Creation, LMS, Session, and Exam teams can lock SLAs. Next reminder date: <strong>{next_rem.isoformat()}</strong>.</p>",
                    )
                st.success(f"Dispatched selective Alliance reminders for {len(target_unis_sel)} university(ies).")

        if btn_c2.button("📧 Send Selective Department SLA Reminder", use_container_width=True):
            if not target_unis_sel or not target_depts_sel:
                st.warning("Select at least one university and one department.")
            else:
                sent_cnt = 0
                for u_item in target_unis_sel:
                    for d_item in target_depts_sel:
                        matching_tasks = [
                            a for a in st.session_state.activities
                            if a["university"] == u_item and a["department"] == d_item and a["status"] not in ("Completed", "Closed / Verified")
                        ]
                        if matching_tasks:
                            send_sla_commitment_email_to_members(u_item, matching_tasks[0]["admissionBatch"], d_item, matching_tasks)
                            sent_cnt += 1
                st.success(f"Sent {sent_cnt} targeted department SLA reminder email(s).")


# ============================================================================
# STAGE 3: SCHEDULE & BRIDGE ACTIVITIES
# ============================================================================
elif current_stage_idx == 2:
    st.subheader("Step 3 of 6: Master Schedule & Intermediate Bridge Activities")
    st.caption("Edit milestone timelines inline or insert custom Bridge Activities (e.g., pre-onboarding SLM orientation) during YTBP windows.")

    if not filtered_df.empty:
        edited = st.data_editor(
            filtered_df[["id", "university", "admissionBatch", "semester", "department", "title", "displayDate", "endDate", "status", "notes"]],
            use_container_width=True,
            num_rows="dynamic",
            disabled=["id"],
            key="master_schedule_editor",
        )
        if st.button("💾 Save Schedule Edits", type="primary"):
            updated_map = edited.set_index("id").to_dict(orient="index")
            new_acts = []
            for act in st.session_state.activities:
                if act["id"] in updated_map:
                    act.update(updated_map[act["id"]])
                    new_acts.append(act)
                elif act["id"] not in set(filtered_df["id"]):
                    new_acts.append(act)
            st.session_state.activities = new_acts
            st.success("Master schedule updated!")
            st.rerun()

    with st.expander("➕ Add Custom Bridge / Intermediate Activity"):
        with st.form("bridge_form"):
            b_uni = st.selectbox("University", [u["name"] for u in st.session_state.universities])
            b_dept = st.selectbox("Owner Department", ["Content Creation Dept", "LMS Operations", "Online Session Dept", "Exam Department"])
            b_title = st.text_input("Bridge Activity Title", value="Bridge Activity: Pre-Term SLM & Orientation Readiness")
            b_date = st.date_input("Target Date", value=date.today() + timedelta(days=10))
            if st.form_submit_button("✅ Add Bridge Activity", type="primary"):
                st.session_state.activities.insert(
                    0,
                    {
                        "id": f"brg-{int(time.time())}",
                        "university": b_uni,
                        "admissionBatch": "July 2026",
                        "academicSession": "July 2026 – June 2027",
                        "program": "MBA",
                        "specialization": "General",
                        "semester": "Sem 1",
                        "department": b_dept,
                        "category": "Bridge / Intermediate Activity",
                        "title": b_title,
                        "startDate": b_date.isoformat(),
                        "endDate": b_date.isoformat(),
                        "displayDate": b_date.strftime("%d %b %Y"),
                        "status": "Planned",
                        "managerDeadline": "",
                        "owner": f"{b_dept} Lead",
                        "notes": "Custom bridge activity added in Step 3.",
                    },
                )
                st.success("Added Bridge Activity!")
                st.rerun()


# ============================================================================
# STAGE 4: ROLE-LOCKED EXECUTION (CONTENT CREATION -> LMS -> SESSION -> EXAM)
# ============================================================================
elif current_stage_idx == 3:
    st.subheader("Step 4 of 6: Role-Locked Execution (Content Creation → LMS → Online Session → Exam)")
    st.caption("Stage 1: Content Creation (SLM) → Stage 2: LMS Operations → Stage 3: Online Session Dept → Stage 4: Exam Department. Commit target dates within 24 hours.")

    stages_cfg = [
        ("Content Creation Dept", "📚 Stage 1: Content Creation (SLM)"),
        ("LMS Operations", "💻 Stage 2: LMS Operations"),
        ("Online Session Dept", "🎥 Stage 3: Online Session Dept"),
        ("Exam Department", "📝 Stage 4: Exam Department"),
    ]
    cols = st.columns(4)

    for col, (dept_name, heading) in zip(cols, stages_cfg):
        with col:
            st.markdown(f"#### {heading}")
            can_edit_dept = perms["can_edit_all_depts"] or (dept_name in perms["allowed_departments"])
            dept_tasks = [a for a in st.session_state.activities if a["department"] == dept_name]
            if sel_uni != "All":
                dept_tasks = [a for a in dept_tasks if a["university"] == sel_uni]

            if not dept_tasks:
                st.info("No tasks in scope.")
            for task in dept_tasks:
                with st.container(border=True):
                    st.markdown(f"**{task['title']}**")
                    st.caption(f"🏛️ {task['university']} • {task['semester']} ({task['admissionBatch']})")
                    st.caption(f"📅 Official: {task['displayDate']} | Target: `{task['endDate']}`")
                    st.markdown(f"Status: **`{task['status']}`** | Deadline: `{task.get('managerDeadline') or 'Not yet committed'}`")

                    if not can_edit_dept:
                        st.caption(f"🔒 Locked: Only {dept_name} can update")
                    else:
                        new_dl = st.date_input(
                            "My Completion Deadline",
                            value=date.today() + timedelta(days=5),
                            key=f"dl_{task['id']}",
                        )
                        remark_txt = st.text_input("Action / SLM Handover Note", value=task.get("notes", ""), key=f"rem_{task['id']}")
                        b1, b2 = st.columns(2)
                        if b1.button("📅 Commit", key=f"com_{task['id']}", use_container_width=True):
                            task["managerDeadline"] = new_dl.isoformat()
                            task["status"] = "In Progress"
                            task["notes"] = remark_txt
                            send_portal_email(
                                to_emails=st.session_state.notification_cc_rules.get(dept_name, "sandeep.shrivastava@university-ops.edu.in"),
                                subject=f"[Deadline Committed] {dept_name} — {task['university']}",
                                headline=f"{dept_name} Committed Target Date: {new_dl.isoformat()}",
                                body_html=f"<p><strong>{display_user_name}</strong> committed target date <strong>{new_dl.isoformat()}</strong> for <em>{task['title']}</em> ({task['university']}).</p>",
                            )
                            st.success("Committed & Admin Notified!")
                            st.rerun()

                        if b2.button("✅ Done", key=f"done_{task['id']}", type="primary", use_container_width=True):
                            task["status"] = "Completed"
                            task["notes"] = remark_txt
                            send_portal_email(
                                to_emails=st.session_state.notification_cc_rules.get(dept_name, "sandeep.shrivastava@university-ops.edu.in"),
                                subject=f"[Deliverable Completed] {dept_name} — {task['university']}",
                                headline=f"Deliverable Completed by {dept_name}",
                                body_html=f"<p><strong>{display_user_name}</strong> marked <em>{task['title']}</em> ({task['university']}) as <strong>Completed</strong>.<br/>Remarks: {remark_txt}</p>",
                            )
                            st.success("Marked Completed!")
                            st.rerun()


# ============================================================================
# STAGE 5: HOD CLOSURE & SLA RECONCILIATION
# ============================================================================
elif current_stage_idx == 4:
    st.subheader("Step 5 of 6: HOD Outcome Date Extraction & SLA Variance Closure")
    st.caption("Enter actual HOD completion statements (e.g., 'Result declared on 12/06/2027') to automatically classify SLA timeliness.")

    for act in st.session_state.activities:
        if sel_uni != "All" and act["university"] != sel_uni:
            continue
        with st.container(border=True):
            c1, c2 = st.columns([2.2, 1])
            with c1:
                st.markdown(f"**{act['title']}** — `{act['department']}`")
                st.caption(f"🏛️ {act['university']} | Batch: {act['admissionBatch']} | Target End Date: `{act['endDate']}` | Status: `{act['status']}`")
                if act.get("slaResult"):
                    sr = act["slaResult"]
                    st.success(f"Verified Actual Date: **{sr['actual_date']}** → **{sr['timeliness']}** ({sr['variance']})")
            with c2:
                hod_stmt = st.text_input("HOD Outcome Statement / Date", placeholder="e.g., 14/05/2027", key=f"hod_{act['id']}")
                if st.button("🏅 Verify & Close SLA", key=f"hod_btn_{act['id']}", use_container_width=True):
                    res = parse_outcome_date_and_variance(hod_stmt, act["endDate"])
                    act["slaResult"] = res
                    act["status"] = "Delayed" if res["timeliness"] == "Delayed" else "Closed / Verified"
                    st.rerun()


# ============================================================================
# STAGE 6: CENTRAL DEPOSITORY & INSTANT ADMIN VAULT DELETION
# ============================================================================
elif current_stage_idx == 5:
    st.subheader("Step 6 of 6: Central Depository & Governance Report Exports")
    st.caption("Unified repository of uploaded academic calendars, instant admin vault deletion, and downloadable CSV/HTML audit reports.")

    exp_c1, exp_c2 = st.columns(2)
    csv_data = filtered_df.to_csv(index=False).encode("utf-8") if not filtered_df.empty else b""
    exp_c1.download_button(
        "📥 Download Master Schedule & SLA Report (CSV)",
        data=csv_data,
        file_name=f"Academic_Operations_Report_{date.today()}.csv",
        mime="text/csv",
        type="primary",
        use_container_width=True,
    )

    html_table = filtered_df.to_html(index=False) if not filtered_df.empty else "<p>No records in current filter.</p>"
    html_report = f"""
    <html><head><meta charset="utf-8"><title>Academic Operations Governance Audit Report</title>
    <style>body{{font-family:sans-serif;padding:24px}}table{{width:100%;border-collapse:collapse;font-size:12px}}th{{background:#111827;color:#fff;padding:8px;text-align:left}}td{{border-bottom:1px solid #e2e8f0;padding:8px}}</style>
    </head><body><h2>Multi-University Academic Operations &amp; SLA Audit Report</h2>
    <p><strong>Generated By:</strong> {display_user_name} ({perms['label']}) | <strong>Date:</strong> {datetime.now().strftime('%Y-%m-%d %H:%M')}</p>
    {html_table}
    </body></html>
    """.encode("utf-8")
    exp_c2.download_button(
        "📄 Download Executive Audit Summary (HTML)",
        data=html_report,
        file_name=f"Governance_Audit_{date.today()}.html",
        mime="text/html",
        use_container_width=True,
    )

    st.markdown("#### Archived Calendar Files in Central Depository")
    can_delete_vault = perms.get("can_upload_calendar") or perms.get("can_manage_users") or user.get("role") == "ADMIN_PORTAL_MANAGER"
    purge_milestones_on_del = (
        st.checkbox(
            "Also remove linked scheduled milestones from Master Schedule when deleting a calendar",
            value=True,
            key="vault_purge_milestones_chk",
        )
        if can_delete_vault
        else False
    )

    if not st.session_state.depository:
        st.info("No academic calendars currently archived in Central Depository.")
    else:
        for rec in list(st.session_state.depository):
            if sel_uni != "All" and rec["university"] != sel_uni:
                continue
            with st.container(border=True):
                v_col1, v_col2 = st.columns([4, 1])
                with v_col1:
                    st.markdown(f"📄 **{rec['fileName']}** — `{rec['sourceType']}` • **{rec['status']}**")
                    st.caption(
                        f"🏛️ {rec['university']} | Batch: {rec['admissionBatch']} | Session: {rec.get('academicSession', 'N/A')} | "
                        f"Scope: {rec.get('semester', 'All')} | Milestones: {rec['extractedCount']} | Uploaded: {rec['uploadedAt']} by {rec['uploadedBy']}"
                    )
                with v_col2:
                    if can_delete_vault:
                        if st.button("🗑️ Delete", key=f"del_vault_{rec['id']}", use_container_width=True):
                            st.session_state.depository = [
                                d for d in st.session_state.depository if d["id"] != rec["id"]
                            ]
                            if purge_milestones_on_del:
                                before_cnt = len(st.session_state.activities)
                                st.session_state.activities = [
                                    a
                                    for a in st.session_state.activities
                                    if not (
                                        a["university"] == rec["university"]
                                        and (
                                            rec["admissionBatch"] in a["admissionBatch"]
                                            or a["admissionBatch"] in rec["admissionBatch"]
                                        )
                                    )
                                ]
                                removed_cnt = before_cnt - len(st.session_state.activities)
                                st.success(f"Deleted '{rec['fileName']}' and purged {removed_cnt} linked milestone(s).")
                            else:
                                st.success(f"Deleted '{rec['fileName']}' from Central Depository.")
                            st.rerun()


# ============================================================================
# STAGE 7: USERS, CONTENT CREATION & MULTI-CC NOTIFICATION RULES
# ============================================================================
elif current_stage_idx == 6:
    st.subheader("Module 7: Users, Department Recipients & Multiple CC Governance")
    st.caption("Configure Primary Recipients (To), comma-separated Multiple Reporting Manager CCs (Cc), and University Alliance Partner mappings.")

    if not perms["can_manage_users"]:
        st.warning("Only Associate Director / Admin Portal Manager can modify user credentials and CC notification rules.")
    else:
        with st.container(border=True):
            st.markdown("#### 📬 Department Primary Recipients (`To`) & Multiple Reporting Manager CCs (`Cc`)")
            for dept_key in [
                "Content Creation Dept",
                "LMS Operations",
                "Online Session Dept",
                "Exam Department",
                "Academic Audit",
                "Alliance Partners",
            ]:
                c_to, c_cc = st.columns(2)
                st.session_state.notification_rules[dept_key] = c_to.text_input(
                    f"{dept_key} — Primary Recipient(s) [To]",
                    value=st.session_state.notification_rules.get(dept_key, ""),
                    key=f"to_{dept_key}",
                )
                st.session_state.notification_cc_rules[dept_key] = c_cc.text_input(
                    f"{dept_key} — Multiple Reporting Manager CCs [Cc, comma-separated]",
                    value=st.session_state.notification_cc_rules.get(dept_key, ""),
                    key=f"cc_{dept_key}",
                )

        with st.container(border=True):
            st.markdown("#### 🤝 University-Wise Alliance Partner Assignment")
            for u_obj in st.session_state.universities:
                u_n = u_obj["name"]
                st.session_state.alliance_partner_map[u_n] = st.text_input(
                    f"Alliance Partner Email(s) for {u_n}",
                    value=st.session_state.alliance_partner_map.get(u_n, ""),
                    key=f"ap_{u_obj['id']}",
                )

        with st.container(border=True):
            st.markdown("#### 👥 Authorized Portal Users Directory")
            st.dataframe(pd.DataFrame(st.session_state.authorized_users), use_container_width=True)
            with st.form("add_portal_user_form"):
                u1, u2, u3, u4 = st.columns(4)
                nu_name = u1.text_input("Full Name")
                nu_email = u2.text_input("Institutional Email")
                nu_mob = u3.text_input("Mobile (+91...)")
                nu_role = u4.selectbox("Role", list(ROLE_PERMISSIONS.keys()))
                if st.form_submit_button("➕ Add Authorized User", type="primary"):
                    if nu_name.strip() and nu_email.strip():
                        st.session_state.authorized_users.append(
                            {
                                "email": nu_email.strip(),
                                "mobile": nu_mob.strip(),
                                "name": nu_name.strip(),
                                "role": nu_role,
                                "universities": "All",
                            }
                        )
                        st.success(f"Added {nu_name.strip()} ({nu_role})!")
                        st.rerun()

        if st.session_state.email_dispatch_logs:
            st.markdown("#### 📜 Live Outbound Email & Multiple-CC Audit Log")
            st.dataframe(pd.DataFrame(st.session_state.email_dispatch_logs), use_container_width=True)
