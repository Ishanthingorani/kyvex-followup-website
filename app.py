from __future__ import annotations

import hashlib
import io
from datetime import datetime, timezone

import pandas as pd
import streamlit as st

st.set_page_config(page_title="KYVEX Follow-Up Portal", page_icon="📨", layout="wide")

st.markdown("""
<style>
.block-container {max-width: 1050px; padding-top: 2rem;}
div[data-testid="stMetric"] {background: #f5f8fc; padding: 14px; border-radius: 12px;}
</style>
""", unsafe_allow_html=True)


def verify_login(username: str, password: str):
    try:
        users = st.secrets["users"]
        record = users.get(username)
        if not record:
            return None
        # Secrets are held by Streamlit, not in the Git repository.
        if password == record.get("password"):
            return {"username": username, "role": record.get("role", "user")}
    except Exception:
        return None
    return None


def login_screen():
    st.title("KYVEX GLOBAL")
    st.subheader("Follow-Up Automation Portal")
    st.caption("Sign in with the account created by your administrator.")
    with st.form("login_form"):
        username = st.text_input("User ID")
        password = st.text_input("Password", type="password")
        submitted = st.form_submit_button("Login", use_container_width=True)
    if submitted:
        user = verify_login(username.strip(), password)
        if user:
            st.session_state.user = user
            st.rerun()
        st.error("Invalid user ID or password. Check your credentials.")
    st.divider()
    st.caption("For account access, contact your website administrator.")


def dashboard():
    user = st.session_state.user
    left, right = st.columns([4, 1])
    with left:
        st.title("Follow-Up Dashboard")
        st.caption(f"Signed in as **{user['username']}**")
    with right:
        if st.button("Log out", use_container_width=True):
            st.session_state.pop("user", None)
            st.session_state.pop("uploaded_file", None)
            st.rerun()

    st.info(
        "This is the initial website preview. Excel upload and validation are available. "
        "Automatic Playwright execution, secure job queue, live progress and result delivery "
        "are not connected in this starter build yet. Do not use this preview for real sending."
    )

    st.subheader("1. Upload customer Excel")
    file = st.file_uploader("Choose an .xlsx file", type=["xlsx"], key=f"excel_{user['username']}")
    if file is not None:
        try:
            data = file.getvalue()
            workbook = pd.ExcelFile(io.BytesIO(data))
            sheet = st.selectbox("Select worksheet", workbook.sheet_names)
            df = pd.read_excel(io.BytesIO(data), sheet_name=sheet, nrows=10)
            st.success(f"File received: {file.name}")
            st.write("Preview (first 10 rows):")
            st.dataframe(df, use_container_width=True)
            st.session_state.uploaded_file = {
                "name": file.name,
                "size": len(data),
                "sha256": hashlib.sha256(data).hexdigest(),
                "sheet": sheet,
                "received_at": datetime.now(timezone.utc).isoformat(),
            }
            st.caption("Upload preview only — no customer messages have been sent.")
        except Exception as exc:
            st.error(f"Could not read this Excel file: {exc}")

    st.subheader("2. Automation status")
    st.metric("Automation jobs", "Not connected")
    st.caption("The existing bot source is included separately in the GitHub project. Integration is the next development stage.")

    if user.get("role") == "admin":
        st.divider()
        st.subheader("Administrator")
        st.write("Configured account IDs are read from Streamlit Secrets. Manage credentials in the private Secrets settings, not in GitHub files.")


if "user" not in st.session_state:
    login_screen()
else:
    dashboard()
