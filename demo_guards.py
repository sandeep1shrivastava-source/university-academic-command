import streamlit as st

# 1. Access Gate & Role Check
def require_team_login():
    if st.session_state.get("authenticated"):
        with st.sidebar:
            st.caption(f"Signed in as **{st.session_state['user_name']}** ({st.session_state['role']})")
            if st.button("Sign out", use_container_width=True):
                st.session_state.clear()
                st.rerun()
        return

    st.title("Team Demo Access")
    with st.form("login_form"):
        user_name = st.text_input("Your Name", placeholder="e.g., Rahul")
        passcode = st.text_input("Demo Passcode", type="password")
        role = st.selectbox("Access Mode", ["Viewer (Read-Only)", "Lead (Full Edit)"])
        submitted = st.form_submit_button("Enter App")

    if submitted:
        expected = st.secrets.get("DEMO_PASSCODE", "team2026")
        if passcode == expected and user_name.strip():
            st.session_state["authenticated"] = True
            st.session_state["user_name"] = user_name.strip()
            st.session_state["role"] = "Admin" if "Lead" in role else "Viewer"
            st.rerun()
        else:
            st.error("Enter your name and valid demo passcode.")
    st.stop()

# 2. Safe Email Dispatch Wrapper
def send_or_preview_email(to_list: list[str], cc_list: list[str], subject: str, body: str, send_fn):
    dry_run = st.session_state.get("dry_run_mode", True)
    if dry_run:
        st.warning("Dry-Run Mode active — email was previewed, not sent via SMTP.")
        with st.expander("View Rendered Email Payload", expanded=True):
            st.write(f"**To:** {', '.join(to_list)}")
            st.write(f"**CC:** {', '.join(cc_list)}")
            st.write(f"**Subject:** {subject}")
            st.code(body, language="text")
        return False

    with st.spinner("Sending email via SMTP..."):
        send_fn(to_list, cc_list, subject, body)
    st.toast("Email dispatched successfully!")
    return True

# 3. Destructive Action Confirmation Dialog
@st.dialog("Confirm Action")
def confirm_destructive_action(action_label: str, warning_text: str, on_confirm):
    st.warning(warning_text)
    col1, col2 = st.columns(2)
    if col1.button(f"Yes, {action_label}", type="primary", use_container_width=True):
        on_confirm()
        st.toast(f"{action_label} completed.")
        st.rerun()
    if col2.button("Cancel", use_container_width=True):
        st.rerun()

# 4. Global Sidebar Guard Controls
def render_demo_sidebar(reset_fn=None):
    with st.sidebar:
        st.divider()
        st.toggle("Email Dry-Run Mode (Safe)", value=True, key="dry_run_mode")
        if st.session_state.get("role") == "Admin" and reset_fn is not None:
            if st.button("Reset Demo Data", use_container_width=True):
                confirm_destructive_action(
                    "Reset Demo Data",
                    "This restores the baseline sample schedules and discards test edits.",
                    reset_fn
                )
