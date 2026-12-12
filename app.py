# ... existing code ...
st.markdown(
    """
    <style>
      .stApp { background-color: #F4F6F9; color: #111827; font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif; }
      section[data-testid="stSidebar"] { background-color: #111827 !important; border-right: 1px solid #1F2937; }
      section[data-testid="stSidebar"] p,
      section[data-testid="stSidebar"] span,
      section[data-testid="stSidebar"] label,
      section[data-testid="stSidebar"] div[data-testid="stMarkdownContainer"] { color: #F9FAFB !important; }
      section[data-testid="stSidebar"] code {
        background-color: #1F2937 !important;
        color: #F9FAFB !important;
        border: 1px solid #374151 !important;
        padding: 3px 8px !important;
        border-radius: 6px !important;
        font-size: 0.78rem !important;
      }
      section[data-testid="stSidebar"] div[data-testid="stAlert"] {
        background-color: rgba(229, 25, 55, 0.18) !important;
        border: 1px solid rgba(229, 25, 55, 0.55) !important;
        border-radius: 10px !important;
      }
      section[data-testid="stSidebar"] div[data-testid="stAlert"] * {
        color: #FFFFFF !important;
        font-weight: 700 !important;
      }
      .sidebar-profile-card {
        background: linear-gradient(145deg, #1F2937 0%, #111827 100%);
        border: 1px solid #374151;
        border-left: 4px solid #E51937;
        border-radius: 12px;
        padding: 12px 14px;
        margin-bottom: 12px;
      }
      .sidebar-role-pill {
        display: inline-block;
        background: rgba(229, 25, 55, 0.22);
        border: 1px solid rgba(229, 25, 55, 0.65);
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
        margin-top: 6px;
        word-break: break-all;
      }
      .hero-banner {
        background: linear-gradient(135deg, #111827 0%, #1E293B 65%, #111827 100%);
        padding: 22px 28px;
        border-radius: 16px;
        color: #FFFFFF;
        margin-bottom: 18px;
        border-bottom: 4px solid #E51937;
        box-shadow: 0 10px 25px -5px rgba(17, 24, 39, 0.22);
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
# ... existing code ...
with st.sidebar:
    display_user_name = user["name"]
    if "sandeep" in display_user_name.lower() and not display_user_name.lower().startswith("dr."):
        display_user_name = f"Dr. {display_user_name}"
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
# ... existing code ...
st.markdown(
    f"""
    <div class="hero-banner">
      <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:8px;">
        <div>
          <span style="font-size:11px;font-weight:800;letter-spacing:0.08em;text-transform:uppercase;color:#FCA5A5 !important;">
            Executive Governance &amp; SLA Delivery Suite
          </span>
          <h2 style="margin:4px 0 0 0;font-size:23px;font-weight:800;">🎓 Multi-University Academic Operations &amp; Depository ({len(st.session_state.universities)} Universities Active)</h2>
        </div>
        <span style="background:rgba(229,25,55,0.25);border:1px solid #E51937;padding:5px 12px;border-radius:999px;font-size:12px;font-weight:700;">
          {perms['label']}
        </span>
      </div>
      <p style="margin:8px 0 0 0;font-size:13px;opacity:0.9;">
        Pipeline: <strong>1. Upload</strong> → <strong>2. Index</strong> → <strong>3. Schedule</strong> → <strong>4. Content → LMS → Session → Exam</strong> → <strong>5. HOD Closure</strong> → <strong>6. Depository</strong>
      </p>
    </div>
    """,
    unsafe_allow_html=True,
)
# ... existing code ...
# ============================================================================
# STAGE 6: CENTRAL DEPOSITORY & GOVERNANCE REPORT EXPORTS
# ============================================================================
elif current_stage_idx == 5:
    st.subheader("Step 6 of 6: Central Depository & Governance Report Exports")
    st.caption("Unified repository of uploaded academic calendars, instant admin vault deletion, and downloadable CSV/HTML audit reports.")

    exp_c1, exp_c2 = st.columns(2)
    csv_data = filtered_df.to_csv(index=False).encode("utf-8")
    exp_c1.download_button(
        "📥 Download Master Schedule & SLA Report (CSV)",
        data=csv_data,
        file_name=f"Academic_Operations_Report_{date.today()}.csv",
        mime="text/csv",
        type="primary",
        use_container_width=True,
    )

    html_report = f"""
    <html><head><meta charset="utf-8"><title>Academic Operations Governance Audit Report</title>
    <style>body{{font-family:sans-serif;padding:24px}}table{{width:100%;border-collapse:collapse;font-size:12px}}th{{background:#111827;color:#fff;padding:8px;text-align:left}}td{{border-bottom:1px solid #e2e8f0;padding:8px}}</style>
    </head><body><h2>Multi-University Academic Operations & SLA Audit Report</h2>
    <p><strong>Generated By:</strong> {user['name']} ({perms['label']}) | <strong>Date:</strong> {datetime.now().strftime('%Y-%m-%d %H:%M')}</p>
    {filtered_df[['university', 'admissionBatch', 'program', 'semester', 'department', 'title', 'displayDate', 'status', 'managerDeadline']].to_html(index=False)}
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
    purge_milestones_on_del = st.checkbox(
        "Also remove linked scheduled milestones from Master Schedule when deleting a calendar",
        value=True,
        key="vault_purge_milestones_chk",
    ) if can_delete_vault else False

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
                                    a for a in st.session_state.activities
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
# ... existing code ...
