# ... existing code ...
ROLE_PERMISSIONS = {
    "ADMIN_PORTAL_MANAGER": {
        "label": "Associate Director",
        "can_upload_calendar": True,
        "can_add_university": True,
        "can_edit_all_depts": True,
        "can_approve_reports": True,
        "can_manage_users": True,
        "allowed_departments": ["Admin Portal", "Content Creation Dept", "LMS Operations", "Online Session Dept", "Exam Department"],
        "description": "Full governance access across all universities, calendar ingestion, Office Setup & all departments.",
    },
    "CONTENT_MANAGER": {
        "label": "Content Creation Manager",
        "can_upload_calendar": False,
        "can_add_university": False,
        "can_edit_all_depts": False,
        "can_approve_reports": False,
        "can_manage_users": False,
        "allowed_departments": ["Content Creation Dept"],
        "description": "Prepares Self-Learning Material (SLM), e-books & learner study materials for LMS handover against academic calendar timelines.",
    },
    "LMS_MANAGER": {
# ... existing code ...
    rules = [
        {"keywords": ["slm", "study material", "content", "e-book", "ebook", "curriculum", "syllabus", "module upload"], "department": "Content Creation Dept", "category": "LMS Provisioning & Content", "defaultStart": "2026-10-10", "defaultEnd": "2026-10-16"},
        {"keywords": ["orientation", "induction", "commencement of semester", "commencement of first", "commencement of second", "start session", "lms access"], "department": "LMS Operations", "category": "Orientation & Onboarding", "defaultStart": "2026-10-17", "defaultEnd": "2026-10-20"},
# ... existing code ...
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
            {**base_fields, "id": f"ext-{ts}-0", "department": "Content Creation Dept", "category": "LMS Provisioning & Content", "title": "SLM, E-Books & Learner Study Material Handover to LMS Team", "startDate": "2026-07-22", "endDate": "2026-07-31", "displayDate": "22 Jul 2026 – 31 Jul 2026 (Pre-LMS Handover)", "status": "Planned", "owner": "Content Creation Manager", "notes": f"Provide approved SLM & learner resources to LMS team based on {source_label}{multi_prog_note}"},
            {**base_fields, "id": f"ext-{ts}-1", "department": "LMS Operations", "category": "Orientation & Onboarding", "title": "Batch Induction & LMS Self-Learning Portal Activation", "startDate": "2026-08-01", "endDate": "2026-08-10", "displayDate": "01 Aug 2026 – 10 Aug 2026", "status": "Planned", "owner": "LMS Manager", "notes": f"Extracted from {source_label}{multi_prog_note}"},
# ... existing code ...
    return [
        {"id": "usr-1", "name": "Dr. Sandeep Shrivastava", "email": "sandeep.shrivastava@university-ops.edu.in", "mobile": "+919820010001", "role": "ADMIN_PORTAL_MANAGER", "allowed_universities": ["ALL"], "sso_enabled": True, "active": True, "source": "Executive Directory"},
        {"id": "usr-6", "name": "Kavita Joshi", "email": "content.manager@university-ops.edu.in", "mobile": "+919820010006", "role": "CONTENT_MANAGER", "allowed_universities": ["ALL"], "sso_enabled": True, "active": True, "source": "Default Directory"},
        {"id": "usr-2", "name": "Sneha Deshmukh", "email": "lms.manager@university-ops.edu.in", "mobile": "+919820010002", "role": "LMS_MANAGER", "allowed_universities": ["ALL"], "sso_enabled": True, "active": True, "source": "Default Directory"},
# ... existing code ...
def generate_provisional_ytbp_schedule(university_name: str, intake_batch: str, program_name: str = "MBA") -> list:
    yr_match = re.search(r"(202\d)", intake_batch)
    yr = int(yr_match.group(1)) if yr_match else 2026
    is_jan = intake_batch.strip().lower().startswith("jan")
    anchor_start = date(yr, 1, 15) if is_jan else date(yr, 7, 15)
    session_lbl = f"Jan {yr} – June {yr}" if is_jan else f"July {yr} – June {yr + 1}"
    ts = int(datetime.now().timestamp())

    templates = [
        ("Content Creation Dept", "LMS Provisioning & Content", "Provisional SLM & Study Material Handover to LMS (YTBP)", -5, 2),
        ("LMS Operations", "Orientation & Onboarding", "Provisional LMS Access & Orientation Readiness (YTBP)", 0, 7),
        ("Online Session Dept", "Live Online Sessions / PCP", "Provisional Bridge / Foundation Live Sessions (YTBP)", 10, 75),
        ("LMS Operations", "Internal Marks / CIA / Assignments", "Provisional CIA / Assignment Portal Readiness (YTBP)", 60, 95),
        ("Exam Department", "Term-End Examinations", "Provisional Term-End Exam & Hall Ticket Readiness (YTBP)", 110, 135),
    ]
# ... existing code ...
def get_initial_activities():
    return [
        {"id": "dypu-s1-0", "university": "D.Y. Patil Deemed to be University, Navi Mumbai", "admissionBatch": "Jan 2027", "academicSession": "Jan 2027 – June 2027", "program": "MBA", "specialization": "General", "semester": "Sem 1", "department": "Content Creation Dept", "category": "LMS Provisioning & Content", "title": "SLM, E-Books & Learner Guide Handover to LMS Team", "startDate": "2027-01-02", "endDate": "2027-01-06", "displayDate": "02 Jan 2027 – 06 Jan 2027 (Prior to LMS Go-Live)", "status": "Completed", "owner": "Content Creation Manager", "notes": "Deliver semester SLM PDFs, study guides & syllabus structure to LMS Operations for learner upload.", "deptPlans": [], "closureProof": None},
        {"id": "dypu-s1-1", "university": "D.Y. Patil Deemed to be University, Navi Mumbai", "admissionBatch": "Jan 2027", "academicSession": "Jan 2027 – June 2027", "program": "MBA", "specialization": "General", "semester": "Sem 1", "department": "LMS Operations", "category": "Orientation & Onboarding", "title": "Orientation Session & New LMS Access (Within 48 Hrs of Fee/Doc Verification)", "startDate": "2027-01-05", "endDate": "2027-01-31", "displayDate": "January 2027 (LMS within 48 Hours)", "status": "Completed", "owner": "LMS Manager", "notes": "Subject to receipt of all mandatory documents, fee payment & eligibility norms.", "deptPlans": [], "closureProof": None},
# ... existing code ...
        {"id": "svu-s1-0", "university": "Sri Venkateswara University (CDOE), Tirupati", "admissionBatch": "July 2026", "academicSession": "July 2026 – June 2027", "program": "M.Com", "specialization": "Accounting & Taxation", "semester": "Sem 1", "department": "Content Creation Dept", "category": "LMS Provisioning & Content", "title": "PG Semester-I SLM & Course Material Package Delivery to LMS", "startDate": "2026-10-10", "endDate": "2026-10-15", "displayDate": "10th Oct 2026 – 15th Oct 2026", "status": "Completed", "owner": "Content Creation Manager", "notes": "Verified SLM modules handed over to LMS Operations ahead of 17th Oct orientation.", "deptPlans": [], "closureProof": None},
        {"id": "svu-s1-1", "university": "Sri Venkateswara University (CDOE), Tirupati", "admissionBatch": "July 2026", "academicSession": "July 2026 – June 2027", "program": "M.Com", "specialization": "Accounting & Taxation", "semester": "Sem 1", "department": "LMS Operations", "category": "Orientation & Onboarding", "title": "Commencement of Semester-I & PG Orientation / Induction", "startDate": "2026-10-17", "endDate": "2026-10-17", "displayDate": "17th October 2026", "status": "Completed", "owner": "LMS Manager", "notes": "Mandatory orientation and induction for all PG programs.", "deptPlans": [], "closureProof": None},
# ... existing code ...
if "notification_rules" not in st.session_state:
    st.session_state.notification_rules = {
        "Content Creation Dept": [u["email"] for u in st.session_state.authorized_users if u["role"] == "CONTENT_MANAGER"],
        "LMS Operations": [u["email"] for u in st.session_state.authorized_users if u["role"] == "LMS_MANAGER"],
        "Online Session Dept": [u["email"] for u in st.session_state.authorized_users if u["role"] == "SESSION_MANAGER"],
        "Exam Department": [u["email"] for u in st.session_state.authorized_users if u["role"] == "EXAM_MANAGER"],
        "Academic Audit": [u["email"] for u in st.session_state.authorized_users if u["role"] == "AUDITOR"],
        "ADMIN_UPDATES": [u["email"] for u in st.session_state.authorized_users if u["role"] == "ADMIN_PORTAL_MANAGER"],
    }
if "notification_cc_rules" not in st.session_state:
    default_admin_cc = [u["email"] for u in st.session_state.authorized_users if u["role"] == "ADMIN_PORTAL_MANAGER"]
    st.session_state.notification_cc_rules = {
        "Content Creation Dept": list(default_admin_cc),
        "LMS Operations": list(default_admin_cc),
        "Online Session Dept": list(default_admin_cc),
        "Exam Department": list(default_admin_cc),
        "Academic Audit": list(default_admin_cc),
        "ALLIANCE_PARTNER": list(default_admin_cc),
        "ADMIN_UPDATES": [],
    }
# ... existing code ...
if "office_departments" not in st.session_state:
    st.session_state.office_departments = [
        {
            "name": "Content Creation Dept",
            "stepTitle": "Stage 1: SLM & Study Material",
            "leadName": "Kavita Joshi",
            "designation": "Content Creation Lead",
            "email": "content.manager@university-ops.edu.in",
            "ccEmails": ["sandeep.shrivastava@university-ops.edu.in", "ops.escalation@university-ops.edu.in"],
        },
        {
            "name": "LMS Operations",
            "stepTitle": "Stage 2: LMS Setup & Content",
            "leadName": "Sneha Deshmukh",
            "designation": "LMS Lead",
            "email": "lms.manager@university-ops.edu.in",
            "ccEmails": ["sandeep.shrivastava@university-ops.edu.in", "ops.escalation@university-ops.edu.in"],
        },
        {
            "name": "Online Session Dept",
            "stepTitle": "Stage 3: Live Classes & PCP",
            "leadName": "Anand Kulkarni",
            "designation": "Academic Delivery Lead",
            "email": "session.manager@university-ops.edu.in",
            "ccEmails": ["sandeep.shrivastava@university-ops.edu.in", "faculty.desk@university-ops.edu.in"],
        },
        {
            "name": "Exam Department",
            "stepTitle": "Stage 4: CIA & Final Exams",
            "leadName": "Prof. Meera Nair",
            "designation": "Controller of Examinations",
            "email": "exam.manager@university-ops.edu.in",
            "ccEmails": ["sandeep.shrivastava@university-ops.edu.in", "exam.audit@university-ops.edu.in"],
        },
    ]
# ... existing code ...
            with st.container(border=True):
                st.markdown("#### 🛡️ Login & Access Guidelines")
                st.markdown(
                    "1. **Registered Institutional ID Only:** Enter your pre-authorized official email ID (or registered mobile number) to request a login code.\n\n"
                    "2. **6-Digit One-Time Password (OTP):** Click **Send 6-Digit Verification OTP** and check your inbox (or Spam/Updates folder). Each OTP is valid for **5 minutes**.\n\n"
                    "3. **Role-Based Workspace Routing:** Upon verification, you are automatically routed to your assigned operational module (*Content Creation Dept*, *LMS Operations*, *Online Session Dept*, *Exam Department*, or *Academic Operations*).\n\n"
                    "4. **Access & Troubleshooting:** If you see an *Access Denied* message or need university/department permissions updated, contact your **Associate Director / Admin Portal Manager**."
                )
# ... existing code ...
                    if u_rec["role"] in ["CONTENT_MANAGER", "LMS_MANAGER", "SESSION_MANAGER", "EXAM_MANAGER"]:
                        st.session_state.active_stage_idx = 3
# ... existing code ...
STAGE_NAV_ITEMS = [
    (0, "1️⃣ Upload & Extract"),
    (1, "2️⃣ Calendar Index"),
    (2, "3️⃣ Schedule & Bridge"),
    (3, "4️⃣ Content → LMS → Session → Exam"),
    (4, "5️⃣ HOD Closure & SLA"),
    (5, "6️⃣ Central Depository"),
    (6, "🔐 Users & SSO Rights"),
]
# ... existing code ...
                if st.button("⚡ Generate Provisional YTBP & Email Alliance Partner", use_container_width=True):
                    prov_rows = generate_provisional_ytbp_schedule(prov_uni, prov_batch, prov_prog.strip() or "MBA")
                    st.session_state.activities = prov_rows + st.session_state.activities
                    for d_k in ["Content Creation Dept", "LMS Operations", "Online Session Dept", "Exam Department"]:
                        d_sub = [r for r in prov_rows if r["department"] == d_k]
                        send_sla_commitment_email_to_members(
# ... existing code ...
        st.markdown("#### 📬 Dynamic Notification Recipient Rules (Primary & Reporting Manager CC)")
        with st.form("dynamic_notification_rules_form"):
            nr0, nr0_cc = st.columns(2)
            content_emails_str = nr0.text_input("Content Creation Dept Primary Recipients (To)", value=", ".join(st.session_state.notification_rules.get("Content Creation Dept", [])))
            content_cc_str = nr0_cc.text_input("Content Creation Reporting Manager CC", value=", ".join(st.session_state.notification_cc_rules.get("Content Creation Dept", [])))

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
                st.session_state.notification_rules["Content Creation Dept"] = _split_emails(content_emails_str)
                st.session_state.notification_rules["LMS Operations"] = _split_emails(lms_emails_str)
                st.session_state.notification_rules["Online Session Dept"] = _split_emails(sess_emails_str)
                st.session_state.notification_rules["Exam Department"] = _split_emails(exam_emails_str)
                st.session_state.notification_rules["ADMIN_UPDATES"] = _split_emails(admin_emails_str)
                st.session_state.notification_cc_rules["Content Creation Dept"] = _split_emails(content_cc_str)
                st.session_state.notification_cc_rules["LMS Operations"] = _split_emails(lms_cc_str)
                st.session_state.notification_cc_rules["Online Session Dept"] = _split_emails(sess_cc_str)
                st.session_state.notification_cc_rules["Exam Department"] = _split_emails(exam_cc_str)
                st.session_state.notification_cc_rules["ALLIANCE_PARTNER"] = _split_emails(ap_cc_str)
                st.success("Primary recipients and Reporting Manager CC rules updated!")
                st.rerun()
# ... existing code ...